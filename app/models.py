"""Pydantic schemas for the Plant Care Reminder Backend API."""

from __future__ import annotations

from datetime import date, datetime
from typing import Any, Literal, Optional
from pydantic import BaseModel, Field, field_validator


class LocationInput(BaseModel):
    location: Optional[str] = Field(
        default=None,
        description="City, state/province, region, or country (e.g., 'Pune, India', 'Lahore, Pakistan', 'North India')",
    )
    country: Optional[str] = Field(default=None, description="Explicit country name")
    region: Optional[str] = Field(default=None, description="Optional subregion (e.g., 'North India', 'South India')")
    latitude: Optional[float] = Field(default=None, description="Optional latitude for geo-resolution")
    longitude: Optional[float] = Field(default=None, description="Optional longitude for geo-resolution")


class LocationResolution(BaseModel):
    resolved: bool
    needs_location_prompt: bool = False
    prompt_message: Optional[str] = None
    raw_input: Optional[str] = None
    exact_location: Optional[str] = None
    district: Optional[str] = None
    state: Optional[str] = None
    country: Optional[str] = None
    subregion: Optional[str] = None
    is_indian_subcontinent: bool = False
    matched_dataset_regions: list[str] = Field(default_factory=list)
    confidence: str = "high"


class CarePlanRequest(BaseModel):
    plant_or_crop: str = Field(..., min_length=1, max_length=120, description="Plant or crop name (e.g., 'Wheat', 'Rice', 'Aloe vera', 'Tomato', 'Tulsi')")
    location: Optional[str] = Field(default=None, max_length=160, description="User location string (e.g., 'Hyderabad, India')")
    country: Optional[str] = Field(default=None, max_length=80, description="Country name if explicitly provided")
    region: Optional[str] = Field(default=None, max_length=100, description="Optional region/state")
    latitude: Optional[float] = None
    longitude: Optional[float] = None

    # Optional live/observed farm or plant status for personalized timely notifications
    sowing_date: Optional[date] = Field(default=None, description="Sowing/planting date (YYYY-MM-DD)")
    last_watered_date: Optional[date] = Field(default=None, description="Last watered date (YYYY-MM-DD)")
    last_fertilized_date: Optional[date] = Field(default=None, description="Last fertilized date (YYYY-MM-DD)")
    last_pruned_date: Optional[date] = Field(default=None, description="Last pruned date (YYYY-MM-DD)")
    reference_date: Optional[date] = Field(default=None, description="Date to evaluate reminders against (defaults to today)")

    current_soil_moisture_pct: Optional[float] = Field(default=None, description="Current soil moisture %")
    observed_health_notes: Optional[str] = Field(default=None, max_length=160, description="Observed symptom e.g. 'Yellowing leaves', 'Wilting'")
    observed_pest: Optional[str] = Field(default=None, max_length=160, description="Observed pest e.g. 'Aphids', 'Whiteflies'")
    pest_severity: Optional[str] = Field(default=None, max_length=40, description="Low, Moderate, or High")
    crop_disease_status: Optional[str] = Field(default=None, max_length=40, description="None, Mild, Moderate, or Severe")

    @field_validator(
        "sowing_date",
        "last_watered_date",
        "last_fertilized_date",
        "last_pruned_date",
        "reference_date",
        "current_soil_moisture_pct",
        "latitude",
        "longitude",
        mode="before",
    )
    @classmethod
    def _empty_str_to_none(cls, v: Any) -> Any:
        if isinstance(v, str) and v.strip() == "":
            return None
        return v


class ReminderNotification(BaseModel):
    notification_id: str
    category: Literal["Watering", "Fertilizing", "Pruning", "Pest Control", "Disease Care", "Soil & Moisture", "Sunlight & Microclimate", "Harvest & Stage"]
    priority: Literal["CRITICAL", "HIGH", "MEDIUM", "LOW"]
    status: Literal["OVERDUE", "DUE_TODAY", "UPCOMING", "ACTION_REQUIRED", "ON_TRACK"]
    title: str
    message: str
    due_date: str
    days_until_due: int
    interval_days: Optional[int] = None
    recommended_action: str
    dataset_basis: str


class RemedyItem(BaseModel):
    issue_type: str
    issue_name: str
    severity: str
    symptoms: str
    organic_remedy: str
    chemical_or_ipm_remedy: str
    preventive_care: str
    dataset_source: str


class MaintenanceTaskItem(BaseModel):
    task_id: str
    category: str
    title: str
    details: str
    frequency: str
    priority: Literal["CRITICAL", "HIGH", "MEDIUM", "LOW"] = "MEDIUM"
    dataset_source: str


class CountryComparisonRow(BaseModel):
    country: str
    region: str
    is_user_country: bool
    crop_name: str
    data_source: str
    record_count: int
    avg_temperature_c: Optional[float] = None
    avg_humidity_pct: Optional[float] = None
    avg_rainfall_mm: Optional[float] = None
    avg_soil_moisture_pct: Optional[float] = None
    avg_soil_ph: Optional[float] = None
    irrigation_method: Optional[str] = None
    watering_frequency_days: Optional[int] = None
    fertilizer_type: Optional[str] = None
    pruning_guidance: Optional[str] = None
    disease_or_pest_risk: Optional[str] = None
    avg_yield_kg_per_ha: Optional[float] = None
    notes: str


class CarePlanResponse(BaseModel):
    status: str
    location: LocationResolution
    query_crop: str
    canonical_crop: str
    matched_synonyms: list[str]
    datasets_fetched: list[str]
    dataset_summary: dict[str, Any]
    dataset_sample_rows: dict[str, list[dict[str, Any]]]
    notifications: list[ReminderNotification]
    schedule_calendar: list[dict[str, Any]]
    remedies: list[RemedyItem]
    maintenance_checklist: list[MaintenanceTaskItem] = Field(default_factory=list)
    other_countries_comparison: list[CountryComparisonRow]
    other_countries_summary_text: str
    generated_at: str


class SubscriptionCreate(BaseModel):
    user_id: str = Field(default="default_user", max_length=120)
    plant_or_crop: str = Field(..., min_length=1, max_length=120)
    nickname: Optional[str] = Field(default=None, max_length=160)
    location: str = Field(..., min_length=1, max_length=160)
    sowing_date: Optional[date] = None
    last_watered_date: Optional[date] = None
    last_fertilized_date: Optional[date] = None
    last_pruned_date: Optional[date] = None
    current_soil_moisture_pct: Optional[float] = None
    observed_health_notes: Optional[str] = Field(default=None, max_length=160)
    observed_pest: Optional[str] = Field(default=None, max_length=160)


class MarkCareDoneRequest(BaseModel):
    activity: Literal["watering", "fertilizing", "pruning"]
    completed_date: Optional[date] = None


class MaintenanceLogCreate(BaseModel):
    user_id: str = Field(default="default_user")
    subscription_id: Optional[str] = None
    plant_or_crop: str
    location: Optional[str] = None
    activity_type: Literal["watering", "fertilizing", "pruning", "checklist", "scouting"] = "checklist"
    task_id: Optional[str] = None
    task_title: str = Field(..., min_length=1, max_length=240)
    completed_date: Optional[date] = None
    notes: Optional[str] = Field(default=None, max_length=400)


# --- Authentication, Gmail, Google Authenticator (TOTP) & Location Schemas ---

class RegisterRequest(BaseModel):
    name: str = Field(..., min_length=1, max_length=80)
    identity: str = Field(..., min_length=3, max_length=120, description="Email, Gmail, or 10-15 digit mobile number")
    password: Optional[str] = Field(default=None, min_length=6, description="Required for standard signup; optional for Gmail signup")
    auth_provider: Literal["password", "gmail"] = Field(default="password")
    location: Optional[str] = Field(default=None, description="City, state, or country e.g. 'Pune, India'")
    country: Optional[str] = None
    region: Optional[str] = None
    latitude: Optional[float] = None
    longitude: Optional[float] = None
    enable_google_authenticator: bool = Field(default=False, description="Generate a TOTP secret for Google Authenticator")


class LoginRequest(BaseModel):
    identity: str = Field(..., min_length=3, max_length=120)
    password: Optional[str] = Field(default=None)
    totp_code: Optional[str] = Field(default=None, description="6-digit Google Authenticator code if 2FA is enabled")
    location: Optional[str] = Field(default=None, description="Optional updated location during login")
    country: Optional[str] = None
    region: Optional[str] = None
    latitude: Optional[float] = None
    longitude: Optional[float] = None


class GmailAuthRequest(BaseModel):
    gmail: str = Field(..., description="Gmail address (@gmail.com or @googlemail.com)")
    name: Optional[str] = Field(default=None)
    google_id_token: Optional[str] = Field(default=None, description="Optional Google Identity Services JWT credential")
    totp_code: Optional[str] = Field(default=None, description="6-digit Google Authenticator code if 2FA is enabled on this account")
    location: Optional[str] = Field(default=None, description="User location (city, state, or country)")
    country: Optional[str] = None
    region: Optional[str] = None
    latitude: Optional[float] = None
    longitude: Optional[float] = None


class TotpVerifyRequest(BaseModel):
    identity: str
    totp_code: str = Field(..., min_length=6, max_length=8)


class ClerkSyncRequest(BaseModel):
    email: Optional[str] = None
    name: Optional[str] = None
    totp_enabled: bool = False
    location: Optional[str] = None
    country: Optional[str] = None
    region: Optional[str] = None
    latitude: Optional[float] = None
    longitude: Optional[float] = None


class AuthUserProfile(BaseModel):
    user_id: str
    name: str
    identity: str
    email: Optional[str] = None
    auth_provider: str
    totp_enabled: bool
    location: LocationResolution
    created_at: str


class AuthResponse(BaseModel):
    status: str
    message: str
    access_token: Optional[str] = None
    requires_totp: bool = False
    needs_location_prompt: bool = False
    user: Optional[AuthUserProfile] = None
    totp_setup: Optional[dict[str, Any]] = None
    filtered_crops_preview: Optional[dict[str, Any]] = None

