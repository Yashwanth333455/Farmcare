"""Excel Database Service: loads and queries all plant/crop sheets directly from Microsoft Excel (.xlsx)."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from statistics import mean
from typing import Any, Optional

import openpyxl
import re

from app.config import MASTER_EXCEL_DB
from app.models import LocationResolution, RemedyItem

_CTRL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def sanitize_excel_cell(val: Any, max_len: int = 500) -> Any:
    """Strip control characters and neutralize Excel formula-injection prefixes on untrusted text."""
    if val is None or isinstance(val, (int, float, bool)):
        return val
    text = _CTRL_CHARS_RE.sub("", str(val)).strip()[:max_len]
    if text and text[0] in _FORMULA_PREFIXES:
        return "'" + text
    return text


def _norm(val: Any) -> str:
    return str(val or "").strip().lower()


def _safe_float(val: Any) -> Optional[float]:
    if val is None or val == "":
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def _top_mode(values: list[Any], exclude: tuple[str, ...] = ("", "none", "None")) -> Optional[str]:
    cleaned = [str(v).strip() for v in values if v is not None and str(v).strip() not in exclude]
    if not cleaned:
        return None
    return Counter(cleaned).most_common(1)[0][0]


class ExcelDatabaseService:
    """In-memory indexed reader over plant_care_master_database.xlsx."""

    def __init__(self, excel_path: Path = MASTER_EXCEL_DB) -> None:
        self.excel_path = excel_path
        self.sheets: dict[str, list[dict[str, Any]]] = {}
        self.alias_to_canonical: dict[str, str] = {}
        self.canonical_to_aliases: dict[str, list[str]] = {}
        self._loaded = False

    def ensure_loaded(self) -> None:
        if not self._loaded:
            self.reload()

    def reload(self) -> None:
        if not self.excel_path.exists():
            raise FileNotFoundError(
                f"Excel database not found at {self.excel_path}. Run scripts/build_excel_database.py first."
            )
        wb = openpyxl.load_workbook(self.excel_path, read_only=True, data_only=True)
        loaded: dict[str, list[dict[str, Any]]] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            rows_iter = ws.iter_rows(values_only=True)
            try:
                headers = [str(h).strip() if h is not None else "" for h in next(rows_iter)]
            except StopIteration:
                loaded[name] = []
                continue
            sheet_rows: list[dict[str, Any]] = []
            for row_vals in rows_iter:
                if not any(v is not None and str(v).strip() != "" for v in row_vals):
                    continue
                record = {
                    headers[i]: (row_vals[i] if i < len(row_vals) else None)
                    for i in range(len(headers))
                    if headers[i]
                }
                sheet_rows.append(record)
            loaded[name] = sheet_rows
        wb.close()

        self.sheets = loaded
        self._build_synonym_index()
        self._loaded = True

    def _build_synonym_index(self) -> None:
        self.alias_to_canonical = {}
        self.canonical_to_aliases = {}
        for row in self.sheets.get("Plant_Synonyms", []):
            canonical = str(row.get("Canonical_Name") or "").strip()
            alias = str(row.get("Alias_or_Common_Name") or "").strip()
            if not canonical or not alias:
                continue
            self.alias_to_canonical[_norm(canonical)] = canonical
            self.alias_to_canonical[_norm(alias)] = canonical
            aliases = self.canonical_to_aliases.setdefault(canonical, [])
            for item in (canonical, alias):
                if item not in aliases:
                    aliases.append(item)

    def resolve_crop_terms(self, query: str) -> tuple[str, list[str]]:
        """Resolve a user plant/crop query to canonical name and all known dataset aliases."""
        self.ensure_loaded()
        q = _norm(query)
        canonical = self.alias_to_canonical.get(q)
        if not canonical:
            # Partial match in synonym table
            for alias_key, canon_val in self.alias_to_canonical.items():
                if q in alias_key or alias_key in q:
                    canonical = canon_val
                    break
        if not canonical:
            canonical = query.strip()

        aliases = list(self.canonical_to_aliases.get(canonical, []))
        if query.strip() not in aliases:
            aliases.insert(0, query.strip())
        if canonical not in aliases:
            aliases.insert(0, canonical)
        return canonical, aliases

    def _matches_any_term(self, value: Any, terms: list[str]) -> bool:
        v = _norm(value)
        if not v:
            return False
        norm_terms = [_norm(t) for t in terms if t]
        if v in norm_terms:
            return True
        return any(t in v or v in t for t in norm_terms if len(t) >= 3)

    def list_crops_by_location(self, loc: LocationResolution) -> dict[str, Any]:
        """Filter available crops/plants from the Excel database for the resolved country/region."""
        self.ensure_loaded()
        ds4 = self.sheets.get("Smart_Farm_Sensors", [])
        ds5 = self.sheets.get("Indian_Subcontinent_Care", [])
        ds3 = self.sheets.get("Crop_Irrigation_Cycles", [])
        ds2 = self.sheets.get("Plant_Care_Guide", [])
        ds1 = self.sheets.get("Indoor_Plant_Health", [])
        ds6 = self.sheets.get("Crop_NPK_Recommendations", [])

        country = loc.country or ""
        subregion = loc.subregion or ""
        matched_regions = set(r.lower() for r in loc.matched_dataset_regions)

        # Dataset 5 (Indian Subcontinent Supplement)
        ds5_country_rows = [
            r for r in ds5
            if _norm(r.get("country")) == _norm(country)
        ]
        # Prioritize subregion if India has specific subregion
        ds5_subregion_rows = [
            r for r in ds5_country_rows
            if _norm(r.get("subregion")) == _norm(subregion)
        ]
        ds5_active = ds5_subregion_rows if ds5_subregion_rows else ds5_country_rows

        # Dataset 4 (Smart Farm Sensors)
        ds4_country_rows = [
            r for r in ds4
            if _norm(r.get("region")) in matched_regions or _norm(country) in _norm(r.get("region"))
        ]

        supplement_crops = []
        seen = set()
        for r in (ds5_active + ds5_country_rows):
            name = str(r.get("crop_name") or "").strip()
            if name and name not in seen:
                seen.add(name)
                supplement_crops.append({
                    "crop_name": name,
                    "category": r.get("crop_category"),
                    "country": r.get("country"),
                    "subregion": r.get("subregion"),
                    "season": r.get("season"),
                    "watering_frequency_days": r.get("watering_frequency_days"),
                    "pruning_required": r.get("pruning_required"),
                    "source": "05_indian_subcontinent_supplement.xlsx",
                })

        sensor_crops = sorted({str(r.get("crop_type")).strip() for r in ds4_country_rows if r.get("crop_type")})
        irrigation_crops = sorted({str(r.get("CropType")).strip() for r in ds3 if r.get("CropType")})
        indoor_plants = sorted({
            str(r.get("Species") or r.get("Plant_ID")).strip()
            for r in ds1
            if (r.get("Species") or r.get("Plant_ID"))
        })
        guide_plants_count = len({
            str(r.get("plant_name") or r.get("Plant Name")).strip()
            for r in ds2
            if (r.get("plant_name") or r.get("Plant Name"))
        })
        npk_crops = sorted({str(r.get("label")).strip() for r in ds6 if r.get("label")})

        return {
            "location": loc.model_dump(),
            "indian_subcontinent_filtered_crops": supplement_crops,
            "smart_farm_sensor_crops_in_region": sensor_crops,
            "smart_farm_sensor_row_count": len(ds4_country_rows),
            "general_irrigation_dataset_crops": irrigation_crops,
            "indoor_health_dataset_species": indoor_plants,
            "plant_care_guide_total_unique_species": guide_plants_count,
            "crop_npk_recommendation_crops": npk_crops,
        }

    def fetch_crop_bundle(self, query_crop: str, loc: LocationResolution) -> dict[str, Any]:
        """Fetch all matching records and aggregated facts across all 6 Excel datasets."""
        self.ensure_loaded()
        canonical, aliases = self.resolve_crop_terms(query_crop)

        ds1 = self.sheets.get("Indoor_Plant_Health", [])
        ds2 = self.sheets.get("Plant_Care_Guide", [])
        ds3 = self.sheets.get("Crop_Irrigation_Cycles", [])
        ds4 = self.sheets.get("Smart_Farm_Sensors", [])
        ds5 = self.sheets.get("Indian_Subcontinent_Care", [])
        ds6 = self.sheets.get("Crop_NPK_Recommendations", [])

        m1 = [r for r in ds1 if self._matches_any_term(r.get("Species") or r.get("Plant_ID"), aliases)]
        m2 = [r for r in ds2 if self._matches_any_term(r.get("plant_name") or r.get("Plant Name"), aliases)]
        m3 = [r for r in ds3 if self._matches_any_term(r.get("CropType"), aliases)]
        m4_all = [r for r in ds4 if self._matches_any_term(r.get("crop_type"), aliases)]
        m5_all = [r for r in ds5 if self._matches_any_term(r.get("crop_name"), aliases)]
        m6 = [r for r in ds6 if self._matches_any_term(r.get("label"), aliases)]

        # Filter Dataset 4 & Dataset 5 to user's country/region
        matched_regions = {_norm(reg) for reg in loc.matched_dataset_regions}
        m4_local = [
            r for r in m4_all
            if _norm(r.get("region")) in matched_regions or (loc.country and _norm(loc.country) in _norm(r.get("region")))
        ]
        m5_country = [
            r for r in m5_all
            if loc.country and _norm(r.get("country")) == _norm(loc.country)
        ]
        m5_subregion = [
            r for r in m5_country
            if loc.subregion and _norm(r.get("subregion")) == _norm(loc.subregion)
        ]
        m5_local = m5_subregion or m5_country

        datasets_fetched: list[str] = []
        summary: dict[str, Any] = {}
        samples: dict[str, list[dict[str, Any]]] = {}

        if m1:
            datasets_fetched.append("01_indoor_plant_health.xlsx (Indoor_Plant_Health)")
            w_ml = [v for v in (_safe_float(r.get("Watering_Amount_ml")) for r in m1) if v is not None]
            w_days = [v for v in (_safe_float(r.get("Watering_Frequency_days")) for r in m1) if v is not None]
            temps = [v for v in (_safe_float(r.get("Room_Temperature_C")) for r in m1) if v is not None]
            hums = [v for v in (_safe_float(r.get("Humidity_pct") if r.get("Humidity_pct") is not None else r.get("Humidity_%")) for r in m1) if v is not None]
            moists = [v for v in (_safe_float(r.get("Soil_Moisture_pct") if r.get("Soil_Moisture_pct") is not None else r.get("Soil_Moisture_%")) for r in m1) if v is not None]
            f_ml = [v for v in (_safe_float(r.get("Fertilizer_Amount_ml")) for r in m1) if v is not None]
            h_scores = [v for v in (_safe_float(r.get("Health_Score")) for r in m1) if v is not None]
            summary["indoor_plant_health"] = {
                "matched_rows": len(m1),
                "avg_watering_amount_ml": round(mean(w_ml), 1) if w_ml else None,
                "avg_watering_frequency_days": round(mean(w_days), 1) if w_days else None,
                "common_sunlight_exposure": _top_mode([r.get("Sunlight_Exposure") for r in m1]),
                "avg_room_temp_c": round(mean(temps), 1) if temps else None,
                "avg_humidity_pct": round(mean(hums), 1) if hums else None,
                "avg_soil_moisture_pct": round(mean(moists), 1) if moists else None,
                "common_soil_type": _top_mode([r.get("Soil_Type") for r in m1]),
                "common_fertilizer_type": _top_mode(
                    [r.get("Fertilizer_Type") for r in m1],
                    exclude=("", "none", "None", "no fertilizer", "No fertilizer"),
                ),
                "avg_fertilizer_amount_ml": round(mean(f_ml), 1) if f_ml else None,
                "common_pests": [
                    k for k, _ in Counter(
                        str(r.get("Pest_Presence")).strip()
                        for r in m1
                        if _norm(r.get("Pest_Presence")) not in ("none", "no pest", "")
                    ).most_common(3)
                ],
                "common_health_notes": [
                    k for k, _ in Counter(
                        str(r.get("Health_Notes")).strip()
                        for r in m1
                        if _norm(r.get("Health_Notes")) not in ("none", "no notes", "")
                    ).most_common(3)
                ],
                "avg_health_score": round(mean(h_scores), 2) if h_scores else None,
            }
            samples["Indoor_Plant_Health"] = m1[:5]

        if m2:
            datasets_fetched.append("02_plant_care_guide.xlsx (Plant_Care_Guide)")
            summary["plant_care_guide"] = {
                "matched_rows": len(m2),
                "growth_rate": _top_mode([r.get("growth_rate") or r.get("Growth") for r in m2]),
                "soil": _top_mode([r.get("soil_type") or r.get("Soil") for r in m2]),
                "sunlight": _top_mode([r.get("sunlight") or r.get("Sunlight") for r in m2]),
                "watering_guidance": _top_mode([r.get("watering") or r.get("Watering") for r in m2]),
                "watering_original": _top_mode([r.get("watering_original") for r in m2]),
                "fertilization_type": _top_mode(
                    [r.get("fertilizer_type") or r.get("Fertilization Type") for r in m2],
                    exclude=("",),
                ),
            }
            samples["Plant_Care_Guide"] = m2[:5]

        if m3:
            datasets_fetched.append("03_crop_irrigation_cycles.xlsx (Crop_Irrigation_Cycles)")
            irr_on = [r for r in m3 if str(r.get("Irrigation")).strip() == "1"]
            irr_off = [r for r in m3 if str(r.get("Irrigation")).strip() == "0"]
            on_moist = [v for v in (_safe_float(r.get("SoilMoisture")) for r in irr_on) if v is not None]
            off_moist = [v for v in (_safe_float(r.get("SoilMoisture")) for r in irr_off) if v is not None]
            days = [v for v in (_safe_float(r.get("CropDays")) for r in m3) if v is not None]
            temps = [v for v in (_safe_float(r.get("temperature")) for r in m3) if v is not None]
            hums = [v for v in (_safe_float(r.get("Humidity")) for r in m3) if v is not None]
            summary["crop_irrigation_cycles"] = {
                "matched_rows": len(m3),
                "crop_days_range": f"{int(min(days))}-{int(max(days))} days" if days else None,
                "max_crop_days": int(max(days)) if days else None,
                "irrigation_active_events": len(irr_on),
                "avg_soil_moisture_when_irrigating": round(mean(on_moist), 1) if on_moist else None,
                "avg_soil_moisture_when_not_irrigating": round(mean(off_moist), 1) if off_moist else None,
                "avg_temperature_c": round(mean(temps), 1) if temps else None,
                "avg_humidity_pct": round(mean(hums), 1) if hums else None,
            }
            samples["Crop_Irrigation_Cycles"] = m3[:5]

        if m4_all:
            datasets_fetched.append("04_smart_farm_sensors.xlsx (Smart_Farm_Sensors)")
            active_m4 = m4_local if m4_local else m4_all
            summary["smart_farm_sensors"] = self._summarize_ds4_rows(
                active_m4, scope="country_filtered" if m4_local else "global_fallback_no_local_rows"
            )
            samples["Smart_Farm_Sensors"] = active_m4[:5]

        if m5_all:
            datasets_fetched.append("05_indian_subcontinent_supplement.xlsx (Indian_Subcontinent_Care)")
            active_m5 = m5_local if m5_local else m5_all
            primary = active_m5[0]
            summary["indian_subcontinent_supplement"] = {
                "matched_rows": len(active_m5),
                "scope": "country_filtered" if m5_local else "indian_subcontinent_reference",
                "primary_record": primary,
            }
            samples["Indian_Subcontinent_Care"] = active_m5[:5]

        if m6:
            datasets_fetched.append("06_crop_npk_recommendations.xlsx (Crop_NPK_Recommendations)")
            n_vals = [v for v in (_safe_float(r.get("N")) for r in m6) if v is not None]
            p_vals = [v for v in (_safe_float(r.get("P")) for r in m6) if v is not None]
            k_vals = [v for v in (_safe_float(r.get("K")) for r in m6) if v is not None]
            t_vals = [v for v in (_safe_float(r.get("temperature")) for r in m6) if v is not None]
            h_vals = [v for v in (_safe_float(r.get("humidity")) for r in m6) if v is not None]
            ph_vals = [v for v in (_safe_float(r.get("ph")) for r in m6) if v is not None]
            rain_vals = [v for v in (_safe_float(r.get("rainfall")) for r in m6) if v is not None]
            summary["crop_npk_recommendations"] = {
                "matched_rows": len(m6),
                "labels": sorted({str(r.get("label")).strip() for r in m6 if r.get("label")}),
                "avg_n": round(mean(n_vals), 1) if n_vals else None,
                "avg_p": round(mean(p_vals), 1) if p_vals else None,
                "avg_k": round(mean(k_vals), 1) if k_vals else None,
                "avg_temperature_c": round(mean(t_vals), 1) if t_vals else None,
                "avg_humidity_pct": round(mean(h_vals), 1) if h_vals else None,
                "avg_ph": round(mean(ph_vals), 2) if ph_vals else None,
                "avg_rainfall_mm": round(mean(rain_vals), 1) if rain_vals else None,
            }
            samples["Crop_NPK_Recommendations"] = m6[:5]

        return {
            "canonical_crop": canonical,
            "aliases": aliases,
            "datasets_fetched": datasets_fetched,
            "summary": summary,
            "samples": samples,
            "raw_matches": {
                "ds1": m1,
                "ds2": m2,
                "ds3": m3,
                "ds4_local": m4_local,
                "ds4_all": m4_all,
                "ds5_local": m5_local,
                "ds5_all": m5_all,
                "ds6": m6,
            },
        }

    def _summarize_ds4_rows(self, rows: list[dict[str, Any]], scope: str) -> dict[str, Any]:
        moists = [v for v in (_safe_float(r.get("soil_moisture_%")) for r in rows) if v is not None]
        phs = [v for v in (_safe_float(r.get("soil_pH")) for r in rows) if v is not None]
        temps = [v for v in (_safe_float(r.get("temperature_C")) for r in rows) if v is not None]
        rains = [v for v in (_safe_float(r.get("rainfall_mm")) for r in rows) if v is not None]
        hums = [v for v in (_safe_float(r.get("humidity_%")) for r in rows) if v is not None]
        suns = [v for v in (_safe_float(r.get("sunlight_hours")) for r in rows) if v is not None]
        days = [v for v in (_safe_float(r.get("total_days")) for r in rows) if v is not None]
        yields = [v for v in (_safe_float(r.get("yield_kg_per_hectare")) for r in rows) if v is not None]
        pest_ml = [v for v in (_safe_float(r.get("pesticide_usage_ml")) for r in rows) if v is not None]
        diseases = Counter(str(r.get("crop_disease_status") or "None") for r in rows)
        return {
            "scope": scope,
            "matched_rows": len(rows),
            "regions": sorted({str(r.get("region")) for r in rows if r.get("region")}),
            "avg_soil_moisture_pct": round(mean(moists), 1) if moists else None,
            "avg_soil_ph": round(mean(phs), 2) if phs else None,
            "avg_temperature_c": round(mean(temps), 1) if temps else None,
            "avg_rainfall_mm": round(mean(rains), 1) if rains else None,
            "avg_humidity_pct": round(mean(hums), 1) if hums else None,
            "avg_sunlight_hours": round(mean(suns), 1) if suns else None,
            "common_irrigation_type": _top_mode([r.get("irrigation_type") for r in rows]),
            "common_fertilizer_type": _top_mode([r.get("fertilizer_type") for r in rows]),
            "avg_pesticide_usage_ml": round(mean(pest_ml), 1) if pest_ml else None,
            "avg_total_days": round(mean(days)) if days else None,
            "avg_yield_kg_per_ha": round(mean(yields), 1) if yields else None,
            "disease_status_counts": dict(diseases),
        }

    def fetch_remedies(
        self,
        health_notes: Optional[str] = None,
        pest: Optional[str] = None,
        disease_status: Optional[str] = None,
        soil_moisture_pct: Optional[float] = None,
        moisture_trigger_pct: Optional[float] = None,
        supplement_record: Optional[dict[str, Any]] = None,
        ds1_common_notes: Optional[list[str]] = None,
        ds1_common_pests: Optional[list[str]] = None,
    ) -> list[RemedyItem]:
        """Fetch matching remedies directly from Remedies_Lookup and Indian_Subcontinent_Care Excel sheets."""
        self.ensure_loaded()
        remedy_rows = self.sheets.get("Remedies_Lookup", [])
        results: list[RemedyItem] = []
        seen_keys: set[str] = set()

        def add_from_lookup(issue_name: str, severity_override: Optional[str] = None) -> None:
            key = _norm(issue_name)
            for row in remedy_rows:
                if _norm(row.get("Issue_Name")) == key or key in _norm(row.get("Issue_Name")):
                    uid = f"{row.get('Issue_Type')}:{row.get('Issue_Name')}"
                    if uid in seen_keys:
                        continue
                    seen_keys.add(uid)
                    results.append(
                        RemedyItem(
                            issue_type=str(row.get("Issue_Type") or ""),
                            issue_name=str(row.get("Issue_Name") or ""),
                            severity=severity_override or str(row.get("Severity") or "Moderate"),
                            symptoms=str(row.get("Symptoms") or ""),
                            organic_remedy=str(row.get("Organic_Remedy") or ""),
                            chemical_or_ipm_remedy=str(row.get("Chemical_or_IPM_Remedy") or ""),
                            preventive_care=str(row.get("Preventive_Care") or ""),
                            dataset_source=str(row.get("Dataset_Source") or "Remedies_Lookup"),
                        )
                    )

        if health_notes and _norm(health_notes) not in ("none", "dark green color", "new bud", "strong stem"):
            add_from_lookup(health_notes)
        if pest and _norm(pest) != "none":
            add_from_lookup(pest)
        if disease_status and _norm(disease_status) != "none":
            add_from_lookup(disease_status, severity_override=disease_status)

        if soil_moisture_pct is not None and moisture_trigger_pct is not None:
            if soil_moisture_pct < moisture_trigger_pct:
                add_from_lookup("Low Soil Moisture / Drought Stress", severity_override="High")
            elif soil_moisture_pct > 62.0 and not (supplement_record and _norm(supplement_record.get("crop_name")) == "rice"):
                add_from_lookup("Waterlogging / Excess Moisture", severity_override="High")

        # Include crop-specific remedies from Dataset 5 (Indian Subcontinent Care)
        if supplement_record:
            pests_text = str(supplement_record.get("common_pests_diseases") or "")
            remedy_text = str(supplement_record.get("remedies_and_ipm") or "")
            if remedy_text:
                results.append(
                    RemedyItem(
                        issue_type="Crop-Specific IPM",
                        issue_name=pests_text or f"{supplement_record.get('crop_name')} Common Pests & Diseases",
                        severity="Preventive / Active",
                        symptoms=f"Monitor for: {pests_text}",
                        organic_remedy=remedy_text,
                        chemical_or_ipm_remedy=remedy_text,
                        preventive_care=str(supplement_record.get("other_care_activities") or ""),
                        dataset_source=f"05_indian_subcontinent_supplement.xlsx ({supplement_record.get('data_source')})",
                    )
                )

        # Also include top dataset-observed issues if user didn't pass explicit observations
        if not results:
            for note in (ds1_common_notes or [])[:2]:
                if _norm(note) not in ("dark green color", "new bud", "strong stem", "none"):
                    add_from_lookup(note)
            for p in (ds1_common_pests or [])[:2]:
                add_from_lookup(p)

        return results


db_service = ExcelDatabaseService()
