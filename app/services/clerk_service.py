"""Clerk JWT verification (JWKS RS256), Backend API user lookup, and Excel/Location sync."""

from __future__ import annotations

from datetime import datetime
from typing import Any, Optional

import httpx
import jwt
from jwt import PyJWKClient

from app.config import CLERK_FRONTEND_API, CLERK_JWKS_URL, CLERK_PUBLISHABLE_KEY, CLERK_SECRET_KEY
from app.models import AuthResponse, ClerkSyncRequest, LocationInput
from app.services.auth_service import auth_service
from app.services.excel_db_service import db_service
from app.services.location_service import resolve_location


class ClerkService:
    """Verifies Clerk session tokens and syncs Clerk users + locations with FarmCare Excel DB."""

    def __init__(self) -> None:
        self._jwks_client: Optional[PyJWKClient] = None

    def _get_jwks_client(self) -> Optional[PyJWKClient]:
        if not CLERK_JWKS_URL:
            return None
        if self._jwks_client is None:
            self._jwks_client = PyJWKClient(CLERK_JWKS_URL, cache_keys=True)
        return self._jwks_client

    def verify_clerk_jwt(self, token: str) -> dict[str, Any]:
        """Verify an RS256 Clerk session JWT against Clerk's JWKS endpoint."""
        jwks_client = self._get_jwks_client()
        if jwks_client is None:
            raise ValueError("Clerk JWKS URL is not configured.")
        signing_key = jwks_client.get_signing_key_from_jwt(token)
        decode_kwargs: dict[str, Any] = {
            "algorithms": ["RS256"],
            "leeway": 60,
            "options": {"verify_aud": False},
        }
        if CLERK_FRONTEND_API:
            decode_kwargs["issuer"] = CLERK_FRONTEND_API
        return jwt.decode(token, signing_key.key, **decode_kwargs)

    def fetch_clerk_user(self, clerk_user_id: str) -> dict[str, Any]:
        """Fetch verified user details (email, name, 2FA status, metadata) from Clerk Backend API."""
        if not CLERK_SECRET_KEY:
            return {}
        try:
            resp = httpx.get(
                f"https://api.clerk.com/v1/users/{clerk_user_id}",
                headers={"Authorization": f"Bearer {CLERK_SECRET_KEY}"},
                timeout=5.0,
            )
            if resp.status_code == 200:
                return resp.json()
        except Exception:
            pass
        return {}

    def push_location_metadata_to_clerk(
        self, clerk_user_id: str, country: str, subregion: str, raw_location: str
    ) -> None:
        """Persist resolved country/subregion back to Clerk user public_metadata (best-effort)."""
        if not CLERK_SECRET_KEY or not clerk_user_id.startswith("user_"):
            return
        try:
            httpx.patch(
                f"https://api.clerk.com/v1/users/{clerk_user_id}/metadata",
                headers={"Authorization": f"Bearer {CLERK_SECRET_KEY}"},
                json={
                    "public_metadata": {
                        "farmcare_location": raw_location,
                        "farmcare_country": country,
                        "farmcare_subregion": subregion,
                    }
                },
                timeout=4.0,
            )
        except Exception:
            pass

    def sync_clerk_session(self, clerk_token: str, payload: ClerkSyncRequest) -> AuthResponse:
        """Verify Clerk JWT, resolve location, upsert into Excel users.xlsx, and return crops preview."""
        try:
            claims = self.verify_clerk_jwt(clerk_token)
        except Exception as exc:
            return AuthResponse(status="error", message=f"Invalid Clerk session token: {exc}")

        clerk_uid = str(claims.get("sub") or "")
        if not clerk_uid:
            return AuthResponse(status="error", message="Clerk token missing subject (sub).")

        clerk_user = self.fetch_clerk_user(clerk_uid)

        # Resolve email & display name from Clerk API -> request payload -> JWT claims
        email = (payload.email or "").strip().lower()
        if not email and clerk_user:
            primary_id = clerk_user.get("primary_email_address_id")
            for ea in clerk_user.get("email_addresses", []):
                if ea.get("id") == primary_id or not email:
                    email = str(ea.get("email_address") or "").strip().lower()
        if not email and claims.get("email"):
            email = str(claims["email"]).strip().lower()

        name = (payload.name or "").strip()
        if not name and clerk_user:
            first = clerk_user.get("first_name") or ""
            last = clerk_user.get("last_name") or ""
            name = f"{first} {last}".strip()
        if not name:
            name = (email.split("@")[0].replace(".", " ").title() if email else "FarmCare Farmer")

        totp_enabled = bool(
            clerk_user.get("totp_enabled")
            or clerk_user.get("two_factor_enabled")
            or payload.totp_enabled
        )
        provider = "clerk_gmail" if email.endswith(("@gmail.com", "@googlemail.com")) else "clerk"

        identity = email or clerk_uid
        existing = auth_service._find_user(identity) or auth_service._find_user(clerk_uid)

        # Determine location: explicit payload -> Clerk metadata -> existing Excel user record
        meta_loc = ""
        if clerk_user:
            pub = clerk_user.get("public_metadata") or {}
            unsafe = clerk_user.get("unsafe_metadata") or {}
            meta_loc = str(unsafe.get("location") or pub.get("farmcare_location") or "").strip()

        has_new_loc = any(
            v is not None and str(v).strip() != ""
            for v in (payload.location, payload.country, payload.region, payload.latitude, payload.longitude)
        )

        if has_new_loc:
            loc = resolve_location(
                LocationInput(
                    location=payload.location,
                    country=payload.country,
                    region=payload.region,
                    latitude=payload.latitude,
                    longitude=payload.longitude,
                )
            )
        elif existing and (existing.get("raw_location") or existing.get("country")):
            loc = resolve_location(
                LocationInput(
                    location=str(existing.get("raw_location") or "") or None,
                    country=str(existing.get("country") or "") or None,
                    region=str(existing.get("subregion") or "") or None,
                )
            )
        elif meta_loc:
            loc = resolve_location(LocationInput(location=meta_loc))
        else:
            loc = resolve_location(LocationInput())

        now_iso = datetime.now().isoformat(timespec="seconds")

        if loc.needs_location_prompt or not loc.resolved:
            # Save partial user row if needed, and ask frontend to collect location right now
            return AuthResponse(
                status="location_required",
                needs_location_prompt=True,
                message=(
                    f"Welcome {name}! Please enter your city/country or click 'Detect GPS' "
                    "to finish setting up your location-filtered crop care."
                ),
            )

        raw_loc_str = loc.raw_input or f"{loc.subregion}, {loc.country}"
        rec = {
            "user_id": clerk_uid,
            "name": name,
            "identity": identity,
            "email": email,
            "auth_provider": provider,
            "password_hash": existing.get("password_hash", "") if existing else "",
            "totp_secret": existing.get("totp_secret", "") if existing else "",
            "totp_enabled": totp_enabled,
            "raw_location": raw_loc_str,
            "country": loc.country or "",
            "subregion": loc.subregion or "",
            "is_indian_subcontinent": bool(loc.is_indian_subcontinent),
            "created_at": existing.get("created_at", now_iso) if existing else now_iso,
            "last_login_at": now_iso,
        }
        auth_service._upsert_user(rec)

        if has_new_loc:
            self.push_location_metadata_to_clerk(clerk_uid, loc.country or "", loc.subregion or "", raw_loc_str)

        app_token = auth_service._issue_token(identity)
        profile = auth_service._to_profile(rec)
        return AuthResponse(
            status="ok",
            message=f"Signed in with Clerk ({provider}) for {loc.country} ({loc.subregion}).",
            access_token=app_token,
            user=profile,
            filtered_crops_preview=db_service.list_crops_by_location(loc),
        )


clerk_service = ClerkService()
