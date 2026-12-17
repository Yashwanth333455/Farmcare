"""Location, GPS reverse-geocoding (district & state), and dataset region resolution service."""

from __future__ import annotations

from typing import Optional
import httpx

from app.config import INDIAN_SUBCONTINENT_COUNTRIES
from app.models import LocationInput, LocationResolution

SOUTH_INDIAN_STATES = {
    "andhra pradesh",
    "telangana",
    "karnataka",
    "tamil nadu",
    "kerala",
    "puducherry",
    "pondicherry",
    "lakshadweep",
    "andaman and nicobar islands",
    "goa",
    "maharashtra",
    "odisha",
    "chhattisgarh",
}

NORTH_INDIAN_STATES = {
    "jammu and kashmir",
    "ladakh",
    "himachal pradesh",
    "punjab",
    "chandigarh",
    "uttarakhand",
    "haryana",
    "delhi",
    "uttar pradesh",
    "rajasthan",
    "bihar",
    "jharkhand",
    "west bengal",
    "madhya pradesh",
    "gujarat",
    "assam",
    "sikkim",
    "arunachal pradesh",
    "meghalaya",
    "nagaland",
    "manipur",
    "mizoram",
    "tripura",
}

# Cities / states / provinces mapped to (country, subregion, state, dataset4_regions)
LOCATION_INDEX: dict[str, tuple[str, str, Optional[str], list[str]]] = {
    # North India
    "north india": ("India", "North India", None, ["North India"]),
    "delhi": ("India", "North India", "Delhi", ["North India"]),
    "new delhi": ("India", "North India", "Delhi", ["North India"]),
    "punjab": ("India", "North India", "Punjab", ["North India"]),
    "chandigarh": ("India", "North India", "Chandigarh", ["North India"]),
    "ludhiana": ("India", "North India", "Punjab", ["North India"]),
    "amritsar": ("India", "North India", "Punjab", ["North India"]),
    "haryana": ("India", "North India", "Haryana", ["North India"]),
    "gurugram": ("India", "North India", "Haryana", ["North India"]),
    "uttar pradesh": ("India", "North India", "Uttar Pradesh", ["North India"]),
    "lucknow": ("India", "North India", "Uttar Pradesh", ["North India"]),
    "varanasi": ("India", "North India", "Uttar Pradesh", ["North India"]),
    "kanpur": ("India", "North India", "Uttar Pradesh", ["North India"]),
    "agra": ("India", "North India", "Uttar Pradesh", ["North India"]),
    "uttarakhand": ("India", "North India", "Uttarakhand", ["North India"]),
    "dehradun": ("India", "North India", "Uttarakhand", ["North India"]),
    "himachal pradesh": ("India", "North India", "Himachal Pradesh", ["North India"]),
    "himachal": ("India", "North India", "Himachal Pradesh", ["North India"]),
    "shimla": ("India", "North India", "Himachal Pradesh", ["North India"]),
    "jammu": ("India", "North India", "Jammu and Kashmir", ["North India"]),
    "kashmir": ("India", "North India", "Jammu and Kashmir", ["North India"]),
    "srinagar": ("India", "North India", "Jammu and Kashmir", ["North India"]),
    "rajasthan": ("India", "North India", "Rajasthan", ["North India"]),
    "jaipur": ("India", "North India", "Rajasthan", ["North India"]),
    "gujarat": ("India", "West India", "Gujarat", ["North India"]),
    "ahmedabad": ("India", "West India", "Gujarat", ["North India"]),
    "surat": ("India", "West India", "Gujarat", ["North India"]),
    "west bengal": ("India", "East India", "West Bengal", ["North India"]),
    "kolkata": ("India", "East India", "West Bengal", ["North India"]),
    "bihar": ("India", "East India", "Bihar", ["North India"]),
    "patna": ("India", "East India", "Bihar", ["North India"]),
    "jharkhand": ("India", "East India", "Jharkhand", ["North India"]),
    "ranchi": ("India", "East India", "Jharkhand", ["North India"]),
    "madhya pradesh": ("India", "Central India", "Madhya Pradesh", ["North India"]),
    "bhopal": ("India", "Central India", "Madhya Pradesh", ["North India"]),
    "indore": ("India", "Central India", "Madhya Pradesh", ["North India"]),
    "assam": ("India", "Northeast India", "Assam", ["North India"]),
    "guwahati": ("India", "Northeast India", "Assam", ["North India"]),
    "meghalaya": ("India", "Northeast India", "Meghalaya", ["North India"]),
    "sikkim": ("India", "Northeast India", "Sikkim", ["North India"]),
    # South India
    "south india": ("India", "South India", None, ["South India"]),
    "telangana": ("India", "South India", "Telangana", ["South India"]),
    "hyderabad": ("India", "South India", "Telangana", ["South India"]),
    "warangal": ("India", "South India", "Telangana", ["South India"]),
    "andhra pradesh": ("India", "South India", "Andhra Pradesh", ["South India"]),
    "vijayawada": ("India", "South India", "Andhra Pradesh", ["South India"]),
    "visakhapatnam": ("India", "South India", "Andhra Pradesh", ["South India"]),
    "guntur": ("India", "South India", "Andhra Pradesh", ["South India"]),
    "tirupati": ("India", "South India", "Andhra Pradesh", ["South India"]),
    "karnataka": ("India", "South India", "Karnataka", ["South India"]),
    "bengaluru": ("India", "South India", "Karnataka", ["South India"]),
    "bangalore": ("India", "South India", "Karnataka", ["South India"]),
    "mysuru": ("India", "South India", "Karnataka", ["South India"]),
    "tamil nadu": ("India", "South India", "Tamil Nadu", ["South India"]),
    "chennai": ("India", "South India", "Tamil Nadu", ["South India"]),
    "coimbatore": ("India", "South India", "Tamil Nadu", ["South India"]),
    "madurai": ("India", "South India", "Tamil Nadu", ["South India"]),
    "erode": ("India", "South India", "Tamil Nadu", ["South India"]),
    "kerala": ("India", "South India", "Kerala", ["South India"]),
    "kochi": ("India", "South India", "Kerala", ["South India"]),
    "thiruvananthapuram": ("India", "South India", "Kerala", ["South India"]),
    "kozhikode": ("India", "South India", "Kerala", ["South India"]),
    "puducherry": ("India", "South India", "Puducherry", ["South India"]),
    "maharashtra": ("India", "West India", "Maharashtra", ["South India"]),
    "mumbai": ("India", "West India", "Maharashtra", ["South India"]),
    "pune": ("India", "West India", "Maharashtra", ["South India"]),
    "nagpur": ("India", "West India", "Maharashtra", ["South India"]),
    "nashik": ("India", "West India", "Maharashtra", ["South India"]),
    "solapur": ("India", "West India", "Maharashtra", ["South India"]),
    "goa": ("India", "West India", "Goa", ["South India"]),
    "odisha": ("India", "East India", "Odisha", ["South India"]),
    "bhubaneswar": ("India", "East India", "Odisha", ["South India"]),
    "chhattisgarh": ("India", "Central India", "Chhattisgarh", ["South India"]),
    "raipur": ("India", "Central India", "Chhattisgarh", ["South India"]),
    # Generic Subregions / Country
    "west india": ("India", "West India", None, ["South India", "North India"]),
    "east india": ("India", "East India", None, ["North India"]),
    "central india": ("India", "Central India", None, ["North India", "South India"]),
    "northeast india": ("India", "Northeast India", None, ["North India"]),
    "india": ("India", "All India", None, ["North India", "South India"]),
    # Pakistan
    "pakistan": ("Pakistan", "Punjab & Sindh (Indus Basin)", None, ["North India"]),
    "lahore": ("Pakistan", "Punjab & Sindh (Indus Basin)", "Punjab", ["North India"]),
    "karachi": ("Pakistan", "Punjab & Sindh (Indus Basin)", "Sindh", ["North India"]),
    "islamabad": ("Pakistan", "Punjab & Sindh (Indus Basin)", "Islamabad", ["North India"]),
    "multan": ("Pakistan", "Sargodha & Multan (Punjab)", "Punjab", ["North India"]),
    "faisalabad": ("Pakistan", "Punjab & Sindh (Indus Basin)", "Punjab", ["North India"]),
    "sargodha": ("Pakistan", "Sargodha & Khyber Pakhtunkhwa", "Punjab", ["North India"]),
    "sindh": ("Pakistan", "Punjab & Sindh (Indus Basin)", "Sindh", ["North India"]),
    # Bangladesh
    "bangladesh": ("Bangladesh", "Bengal Delta", None, ["North India"]),
    "dhaka": ("Bangladesh", "Bengal Delta", "Dhaka", ["North India"]),
    "rajshahi": ("Bangladesh", "Rajshahi & Dinajpur", "Rajshahi", ["North India"]),
    "chittagong": ("Bangladesh", "Bengal Delta", "Chattogram", ["North India"]),
    "bogra": ("Bangladesh", "Munshiganj & Bogra", "Rajshahi", ["North India"]),
    "sylhet": ("Bangladesh", "Bengal Delta", "Sylhet", ["North India"]),
    # Nepal
    "nepal": ("Nepal", "Terai Plains & Mid-Hills", None, ["North India"]),
    "kathmandu": ("Nepal", "Mid-Hills (Kathmandu/Pokhara/Palpa)", "Bagmati", ["North India"]),
    "pokhara": ("Nepal", "Mid-Hills (Kathmandu/Pokhara/Palpa)", "Gandaki", ["North India"]),
    "terai": ("Nepal", "Terai Plains & Mid-Hills", "Terai", ["North India"]),
    # Sri Lanka
    "sri lanka": ("Sri Lanka", "Dry Zone & Central Highlands", None, ["South India"]),
    "colombo": ("Sri Lanka", "Coastal & Coconut Triangle", "Western Province", ["South India"]),
    "kandy": ("Sri Lanka", "Central Highlands (Kandy/Nuwara Eliya)", "Central Province", ["South India"]),
    "anuradhapura": ("Sri Lanka", "Dry Zone (Anuradhapura/Polonnaruwa)", "North Central Province", ["South India"]),
    # Bhutan
    "bhutan": ("Bhutan", "Thimphu & Paro Valleys", None, ["North India"]),
    "thimphu": ("Bhutan", "Thimphu & Paro Valleys", "Thimphu", ["North India"]),
    "paro": ("Bhutan", "Thimphu & Paro Valleys", "Paro", ["North India"]),
    # Maldives
    "maldives": ("Maldives", "Atoll Islands", None, ["South India"]),
    "male": ("Maldives", "Atoll Islands", "Malé", ["South India"]),
    # Comparison Regions present in Dataset 4
    "south usa": ("USA", "South USA", None, ["South USA"]),
    "central usa": ("USA", "Central USA", None, ["Central USA"]),
    "usa": ("USA", "Central USA", None, ["Central USA", "South USA"]),
    "united states": ("USA", "Central USA", None, ["Central USA", "South USA"]),
    "texas": ("USA", "South USA", "Texas", ["South USA"]),
    "iowa": ("USA", "Central USA", "Iowa", ["Central USA"]),
    "east africa": ("East Africa", "East Africa", None, ["East Africa"]),
    "kenya": ("East Africa", "East Africa", "Nairobi", ["East Africa"]),
    "nairobi": ("East Africa", "East Africa", "Nairobi", ["East Africa"]),
    "tanzania": ("East Africa", "East Africa", None, ["East Africa"]),
    "uganda": ("East Africa", "East Africa", None, ["East Africa"]),
    "ethiopia": ("East Africa", "East Africa", None, ["East Africa"]),
}

COUNTRY_ONLY_KEYS = {
    "india",
    "pakistan",
    "bangladesh",
    "nepal",
    "sri lanka",
    "bhutan",
    "maldives",
    "usa",
    "united states",
    "east africa",
}


def reverse_geocode_coords(lat: float, lon: float) -> dict[str, Optional[str]]:
    """Reverse geocode GPS coordinates to locality, district, state, and country via Nominatim."""
    try:
        resp = httpx.get(
            "https://nominatim.openstreetmap.org/reverse",
            params={
                "format": "jsonv2",
                "lat": lat,
                "lon": lon,
                "zoom": 10,
                "addressdetails": 1,
            },
            headers={"User-Agent": "FarmCare-PlantCareApp/1.1 (local-dev)"},
            timeout=4.0,
        )
        if resp.status_code == 200:
            data = resp.json()
            addr = data.get("address") or {}
            locality = (
                addr.get("city")
                or addr.get("town")
                or addr.get("village")
                or addr.get("suburb")
                or addr.get("municipality")
            )
            district = addr.get("state_district") or addr.get("county") or addr.get("district")
            state = addr.get("state") or addr.get("province") or addr.get("region")
            country = addr.get("country")
            return {
                "locality": locality,
                "district": district,
                "state": state,
                "country": country,
                "display_name": data.get("display_name"),
            }
    except Exception:
        pass
    return {}


def _classify_indian_state_to_dataset(state: Optional[str], lat: Optional[float] = None) -> tuple[str, list[str]]:
    """Map an Indian state (or latitude fallback) to South India vs North India dataset."""
    s = (state or "").strip().lower()
    if s in SOUTH_INDIAN_STATES:
        return "South India", ["South India"]
    if s in NORTH_INDIAN_STATES:
        return "North India", ["North India"]
    if lat is not None:
        if lat < 20.5:
            return "South India", ["South India"]
        return "North India", ["North India"]
    return "All India", ["North India", "South India"]


def resolve_location(loc: LocationInput) -> LocationResolution:
    """Resolve user-supplied location/country/GPS coordinates to exact district, state, country, and dataset region."""
    # 1. If GPS coordinates are provided (and no explicit text overriding them, or GPS detect was triggered)
    if loc.latitude is not None and loc.longitude is not None:
        lat, lon = loc.latitude, loc.longitude
        geo = reverse_geocode_coords(lat, lon)
        if geo.get("country"):
            country = geo["country"]
            state = geo.get("state")
            district = geo.get("district") or geo.get("locality")
            locality = geo.get("locality")

            # Normalize country name
            if country.lower() in ("india", "bharat"):
                country = "India"
                subregion, ds_regions = _classify_indian_state_to_dataset(state, lat)
            else:
                subregion = state or country
                # Check if known comparison/subcontinent country
                c_entry = LOCATION_INDEX.get(country.lower())
                ds_regions = c_entry[3] if c_entry else (["North India"] if lat >= 20.5 else ["South India"])

            exact_parts = [p for p in [locality if locality != district else None, district, state, country] if p]
            exact_str = ", ".join(dict.fromkeys(exact_parts))
            return LocationResolution(
                resolved=True,
                needs_location_prompt=False,
                raw_input=exact_str,
                exact_location=exact_str,
                district=district,
                state=state,
                country=country,
                subregion=subregion,
                is_indian_subcontinent=country in INDIAN_SUBCONTINENT_COUNTRIES,
                matched_dataset_regions=ds_regions,
                confidence="high",
            )

        # Offline bounding-box fallback when reverse geocode is unavailable
        if 5.0 <= lat <= 37.5 and 60.0 <= lon <= 98.0:
            if lat < 10.0 and 79.0 <= lon <= 82.5:
                return LocationResolution(
                    resolved=True,
                    raw_input=f"GPS ({lat:.4f}, {lon:.4f}), Sri Lanka",
                    exact_location=f"GPS ({lat:.4f}, {lon:.4f}), Sri Lanka",
                    country="Sri Lanka",
                    subregion="Sri Lanka",
                    is_indian_subcontinent=True,
                    matched_dataset_regions=["South India"],
                    confidence="medium",
                )
            if 20.5 <= lat <= 26.8 and 88.0 <= lon <= 92.8:
                return LocationResolution(
                    resolved=True,
                    raw_input=f"GPS ({lat:.4f}, {lon:.4f}), Bangladesh",
                    exact_location=f"GPS ({lat:.4f}, {lon:.4f}), Bangladesh",
                    country="Bangladesh",
                    subregion="Bengal Delta",
                    is_indian_subcontinent=True,
                    matched_dataset_regions=["North India"],
                    confidence="medium",
                )
            if 23.5 <= lat <= 37.0 and 60.5 <= lon <= 75.0:
                return LocationResolution(
                    resolved=True,
                    raw_input=f"GPS ({lat:.4f}, {lon:.4f}), Pakistan",
                    exact_location=f"GPS ({lat:.4f}, {lon:.4f}), Pakistan",
                    country="Pakistan",
                    subregion="Indus Basin",
                    is_indian_subcontinent=True,
                    matched_dataset_regions=["North India"],
                    confidence="medium",
                )
            subreg, ds_reg = _classify_indian_state_to_dataset(None, lat)
            return LocationResolution(
                resolved=True,
                raw_input=f"GPS ({lat:.4f}, {lon:.4f}), {subreg}, India",
                exact_location=f"GPS ({lat:.4f}, {lon:.4f}), {subreg}, India",
                country="India",
                subregion=subreg,
                is_indian_subcontinent=True,
                matched_dataset_regions=ds_reg,
                confidence="medium",
            )

    parts = [p.strip() for p in [loc.region, loc.location, loc.country] if p and p.strip()]
    raw_combined = ", ".join(parts)

    if not parts:
        return LocationResolution(
            resolved=False,
            needs_location_prompt=True,
            prompt_message=(
                "Location is required to filter crops for your country. "
                "Please provide your city, district, state, or country (or click Detect GPS)."
            ),
            confidence="none",
        )

    # Check specific cities/states/subregions BEFORE broad country-only keys
    haystack = raw_combined.lower()
    specific_keys = sorted((k for k in LOCATION_INDEX if k not in COUNTRY_ONLY_KEYS), key=len, reverse=True)
    country_keys = sorted((k for k in LOCATION_INDEX if k in COUNTRY_ONLY_KEYS), key=len, reverse=True)

    for key in specific_keys + country_keys:
        if key in haystack:
            country, subregion, state, ds_regions = LOCATION_INDEX[key]
            # Refine dataset region by state if India
            if country == "India" and state:
                ds_subreg, state_ds = _classify_indian_state_to_dataset(state)
                if ds_subreg in ("South India", "North India"):
                    ds_regions = state_ds
            return LocationResolution(
                resolved=True,
                needs_location_prompt=False,
                raw_input=raw_combined,
                exact_location=raw_combined,
                state=state,
                country=country,
                subregion=subregion,
                is_indian_subcontinent=country in INDIAN_SUBCONTINENT_COUNTRIES,
                matched_dataset_regions=ds_regions,
                confidence="high",
            )

    fallback_country = (loc.country or loc.location or "India").strip().title()
    return LocationResolution(
        resolved=True,
        needs_location_prompt=False,
        raw_input=raw_combined,
        exact_location=raw_combined,
        country=fallback_country,
        subregion=(loc.region or fallback_country),
        is_indian_subcontinent=fallback_country in INDIAN_SUBCONTINENT_COUNTRIES,
        matched_dataset_regions=[],
        confidence="low",
    )
