"""Cross-country comparison service ('Suppose if you are in other countries like...')."""

from __future__ import annotations

from collections import Counter, defaultdict
from statistics import mean
from typing import Any

from app.config import REGION_TO_COUNTRY
from app.models import CountryComparisonRow, LocationResolution
from app.services.excel_db_service import _norm, _safe_float, _top_mode


def build_country_comparisons(
    canonical_crop: str,
    loc: LocationResolution,
    raw_matches: dict[str, list[dict[str, Any]]],
) -> tuple[list[CountryComparisonRow], str]:
    """Build comparison rows across user's country and other countries/regions present in the Excel DB."""
    comparisons: list[CountryComparisonRow] = []
    ds4_all = raw_matches.get("ds4_all", [])
    ds5_all = raw_matches.get("ds5_all", [])

    user_country = _norm(loc.country)
    user_subregion = _norm(loc.subregion)
    user_regions = {_norm(r) for r in loc.matched_dataset_regions}

    # 1. Group Dataset 4 rows by region (e.g., North India, South India, South USA, Central USA, East Africa)
    by_region: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for r in ds4_all:
        reg = str(r.get("region") or "").strip()
        if reg:
            by_region[reg].append(r)

    for reg, rows in sorted(by_region.items()):
        country_name, std_subregion = REGION_TO_COUNTRY.get(_norm(reg), (reg, reg))
        same_country = user_country == _norm(country_name)
        is_user = same_country and (
            not user_subregion
            or "all" in user_subregion
            or user_subregion == _norm(std_subregion)
            or _norm(reg) in user_regions
        )

        moists = [v for v in (_safe_float(r.get("soil_moisture_%")) for r in rows) if v is not None]
        phs = [v for v in (_safe_float(r.get("soil_pH")) for r in rows) if v is not None]
        temps = [v for v in (_safe_float(r.get("temperature_C")) for r in rows) if v is not None]
        rains = [v for v in (_safe_float(r.get("rainfall_mm")) for r in rows) if v is not None]
        hums = [v for v in (_safe_float(r.get("humidity_%")) for r in rows) if v is not None]
        yields = [v for v in (_safe_float(r.get("yield_kg_per_hectare")) for r in rows) if v is not None]
        irr = _top_mode([r.get("irrigation_type") for r in rows])
        fert = _top_mode([r.get("fertilizer_type") for r in rows])
        disease_counts = Counter(str(r.get("crop_disease_status") or "None") for r in rows)
        top_dis = ", ".join(f"{k}:{v}" for k, v in disease_counts.most_common(3))

        comparisons.append(
            CountryComparisonRow(
                country=country_name,
                region=std_subregion,
                is_user_country=is_user,
                crop_name=canonical_crop,
                data_source="04_smart_farm_sensors.xlsx",
                record_count=len(rows),
                avg_temperature_c=round(mean(temps), 1) if temps else None,
                avg_humidity_pct=round(mean(hums), 1) if hums else None,
                avg_rainfall_mm=round(mean(rains), 1) if rains else None,
                avg_soil_moisture_pct=round(mean(moists), 1) if moists else None,
                avg_soil_ph=round(mean(phs), 2) if phs else None,
                irrigation_method=irr,
                watering_frequency_days=None,
                fertilizer_type=fert,
                pruning_guidance=None,
                disease_or_pest_risk=top_dis,
                avg_yield_kg_per_ha=round(mean(yields), 1) if yields else None,
                notes=(
                    f"If you are in {country_name} ({std_subregion}): expect avg {round(mean(temps),1) if temps else 'N/A'}°C, "
                    f"rainfall {round(mean(rains),1) if rains else 'N/A'} mm, irrigation '{irr or 'N/A'}', fertilizer '{fert or 'N/A'}'."
                ),
            )
        )

    # 2. Include Dataset 5 Indian Subcontinent entries across countries (India, Pakistan, Bangladesh, Nepal, Sri Lanka, Bhutan)
    ds5_same_country_subregions = [
        _norm(r.get("subregion"))
        for r in ds5_all
        if _norm(r.get("country")) == user_country
    ]
    has_exact_subregion_match = any(
        user_subregion and (user_subregion == s or user_subregion in s or s in user_subregion)
        for s in ds5_same_country_subregions
    )

    for r in ds5_all:
        c_name = str(r.get("country") or "").strip()
        subreg = str(r.get("subregion") or "").strip()
        subreg_norm = _norm(subreg)
        if _norm(c_name) == user_country:
            if has_exact_subregion_match:
                is_user = bool(
                    user_subregion
                    and (user_subregion == subreg_norm or user_subregion in subreg_norm or subreg_norm in user_subregion)
                )
            else:
                is_user = True
        else:
            is_user = False
        t_min = _safe_float(r.get("optimal_temp_c_min"))
        t_max = _safe_float(r.get("optimal_temp_c_max"))
        avg_t = round((t_min + t_max) / 2, 1) if (t_min is not None and t_max is not None) else None
        ph_min = _safe_float(r.get("soil_ph_min"))
        ph_max = _safe_float(r.get("soil_ph_max"))
        avg_ph = round((ph_min + ph_max) / 2, 2) if (ph_min is not None and ph_max is not None) else None
        w_days = _safe_float(r.get("watering_frequency_days"))

        comparisons.append(
            CountryComparisonRow(
                country=c_name,
                region=subreg,
                is_user_country=is_user,
                crop_name=str(r.get("crop_name") or canonical_crop),
                data_source=f"05_indian_subcontinent_supplement.xlsx ({r.get('data_source')})",
                record_count=1,
                avg_temperature_c=avg_t,
                avg_humidity_pct=_safe_float(r.get("optimal_humidity_pct")),
                avg_rainfall_mm=None,
                avg_soil_moisture_pct=_safe_float(r.get("soil_moisture_trigger_pct")),
                avg_soil_ph=avg_ph,
                irrigation_method=str(r.get("irrigation_method") or ""),
                watering_frequency_days=int(w_days) if w_days is not None else None,
                fertilizer_type=str(r.get("fertilizer_type") or ""),
                pruning_guidance=str(r.get("pruning_method_and_season") or ""),
                disease_or_pest_risk=str(r.get("common_pests_diseases") or ""),
                avg_yield_kg_per_ha=None,
                notes=(
                    f"If you are in {c_name} ({subreg}, {r.get('season')}): water every {r.get('watering_frequency_days')} days "
                    f"via {r.get('irrigation_method')}; sowing window {r.get('sowing_window')}."
                ),
            )
        )

    # Sort so user's country comes first, then other Indian subcontinent, then international
    comparisons.sort(key=lambda row: (not row.is_user_country, row.country, row.region))

    other_rows = [row for row in comparisons if not row.is_user_country]
    if other_rows:
        snippets = []
        seen_labels = set()
        for row in other_rows:
            label = f"{row.country} ({row.region})"
            if label in seen_labels:
                continue
            seen_labels.add(label)
            snippets.append(row.notes)
            if len(snippets) >= 5:
                break
        summary_text = (
            f"Showing {canonical_crop} care tailored for {loc.country} ({loc.subregion}). "
            f"Suppose if you are in other countries/regions: " + " | ".join(snippets)
        )
    else:
        summary_text = (
            f"Dataset records for {canonical_crop} are indoor/general care profiles across all countries; "
            f"adjust watering and sunlight for {loc.country} ({loc.subregion}) seasonal heat and monsoon humidity."
        )

    return comparisons, summary_text
