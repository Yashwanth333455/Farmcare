"""Authentication, Gmail Sign-In, Google Authenticator (RFC 6238 TOTP), and Location integration."""

from __future__ import annotations

import base64
from datetime import datetime
import hashlib
import hmac
import json
from pathlib import Path
import re
import secrets
import struct
import time
import threading
from typing import Any, Optional
import uuid
import zipfile

import openpyxl

from app.config import USER_DATA_DIR, USERS_EXCEL_DB
from app.models import (
    AuthResponse,
    AuthUserProfile,
    GmailAuthRequest,
    LocationInput,
    LocationResolution,
    LoginRequest,
    RegisterRequest,
)
from app.services.excel_db_service import db_service, sanitize_excel_cell
from app.services.location_service import resolve_location

USER_HEADERS = [
    "user_id",
    "name",
    "identity",
    "email",
    "auth_provider",
    "password_hash",
    "totp_secret",
    "totp_enabled",
    "raw_location",
    "country",
    "subregion",
    "is_indian_subcontinent",
    "created_at",
    "last_login_at",
]


def _norm_identity(val: str) -> str:
    return val.strip().lower()


def _is_valid_identity(val: str) -> bool:
    s = val.strip()
    return bool(re.match(r"^\d{10,15}$", s) or re.match(r"^[^\s@]+@[^\s@]+\.[^\s@]+$", s))


def _is_gmail(val: str) -> bool:
    s = val.strip().lower()
    return bool(re.match(r"^[^\s@]+@(gmail\.com|googlemail\.com)$", s))


def _hash_password(password: str, salt: Optional[bytes] = None) -> str:
    if salt is None:
        salt = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 120_000)
    return f"{salt.hex()}:{dk.hex()}"


def _verify_password(password: str, stored_hash: str) -> bool:
    if not stored_hash or ":" not in stored_hash:
        return False
    try:
        salt_hex, dk_hex = stored_hash.split(":", 1)
        salt = bytes.fromhex(salt_hex)
        expected = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 120_000).hex()
        return hmac.compare_digest(expected, dk_hex)
    except ValueError:
        return False


# --- RFC 6238 Google Authenticator TOTP ---

def generate_totp_secret() -> str:
    """Generate a 160-bit Base32 secret compatible with Google Authenticator."""
    raw = secrets.token_bytes(20)
    return base64.b32encode(raw).decode("ascii").rstrip("=")


def compute_totp(secret: str, for_time: Optional[int] = None, interval: int = 30, digits: int = 6) -> str:
    """Compute a 6-digit RFC 6238 TOTP code."""
    padded = secret.strip().upper().replace(" ", "")
    padding = (-len(padded)) % 8
    key = base64.b32decode(padded + ("=" * padding), casefold=True)
    counter = int((for_time if for_time is not None else time.time()) // interval)
    msg = struct.pack(">Q", counter)
    digest = hmac.new(key, msg, hashlib.sha1).digest()
    offset = digest[-1] & 0x0F
    code_int = (struct.unpack(">I", digest[offset : offset + 4])[0] & 0x7FFFFFFF) % (10**digits)
    return str(code_int).zfill(digits)


def verify_totp(secret: str, code: str, window: int = 1) -> bool:
    """Verify a 6-digit Google Authenticator code with +-1 time-step tolerance."""
    cleaned = re.sub(r"\s+", "", code or "")
    if not re.match(r"^\d{6}$", cleaned) or not secret:
        return False
    now = int(time.time())
    for step in range(-window, window + 1):
        expected = compute_totp(secret, for_time=now + step * 30)
        if hmac.compare_digest(expected, cleaned):
            return True
    return False


def build_otpauth_uri(secret: str, account_name: str, issuer: str = "FarmCare") -> str:
    from urllib.parse import quote

    label = quote(f"{issuer}:{account_name}")
    iss = quote(issuer)
    return f"otpauth://totp/{label}?secret={secret}&issuer={iss}&algorithm=SHA1&digits=6&period=30"


class AuthService:
    """Excel-backed user account, Gmail, Google Authenticator, and location service."""

    def __init__(self, users_path: Path = USERS_EXCEL_DB) -> None:
        self.users_path = users_path
        self._lock = threading.RLock()
        self.secret_key = self._load_or_create_secret()
        self.sessions: dict[str, str] = {}  # token -> identity

    def _load_or_create_secret(self) -> bytes:
        USER_DATA_DIR.mkdir(parents=True, exist_ok=True)
        sec_path = USER_DATA_DIR / ".auth_secret"
        if sec_path.exists():
            return sec_path.read_bytes()
        key = secrets.token_bytes(32)
        sec_path.write_bytes(key)
        return key

    def _ensure_users_file(self) -> None:
        self.users_path.parent.mkdir(parents=True, exist_ok=True)
        if not self.users_path.exists():
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Users"
            ws.append(USER_HEADERS)
            wb.save(self.users_path)
            return
        try:
            wb = openpyxl.load_workbook(self.users_path, read_only=True, data_only=True)
            if "Users" not in wb.sheetnames:
                raise ValueError("Users sheet is missing")
            wb.close()
        except (zipfile.BadZipFile, ValueError, KeyError, OSError):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Users"
            ws.append(USER_HEADERS)
            wb.save(self.users_path)

    def _save_workbook_atomically(self, wb: openpyxl.Workbook) -> None:
        temp_path = self.users_path.with_name(
            f".{self.users_path.stem}.{uuid.uuid4().hex}.tmp.xlsx"
        )
        try:
            wb.save(temp_path)
            temp_path.replace(self.users_path)
        finally:
            if temp_path.exists():
                temp_path.unlink()

    def _find_user(self, identity: str) -> Optional[dict[str, Any]]:
        with self._lock:
            self._ensure_users_file()
            target = _norm_identity(identity)
            wb = openpyxl.load_workbook(self.users_path, data_only=True)
            ws = wb["Users"]
            rows = list(ws.iter_rows(values_only=True))
            wb.close()
            if len(rows) <= 1:
                return None
            headers = [str(h) for h in rows[0]]
            for r in rows[1:]:
                if not any(r):
                    continue
                rec = {headers[i]: (r[i] if i < len(r) else None) for i in range(len(headers))}
                if _norm_identity(str(rec.get("identity") or "")) == target or (
                    rec.get("email") and _norm_identity(str(rec.get("email"))) == target
                ):
                    return rec
            return None

    def _upsert_user(self, record: dict[str, Any]) -> None:
        with self._lock:
            self._ensure_users_file()
            wb = openpyxl.load_workbook(self.users_path)
            ws = wb["Users"]
            headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
            id_col = headers.index("identity") + 1
            target = _norm_identity(str(record["identity"]))
            row_idx = None
            for r in range(2, ws.max_row + 1):
                if _norm_identity(str(ws.cell(r, id_col).value or "")) == target:
                    row_idx = r
                    break
            safe_cols = {"name", "identity", "email", "raw_location", "country", "subregion"}
            values = [
                sanitize_excel_cell(record.get(h, ""), 200) if h in safe_cols else record.get(h, "")
                for h in USER_HEADERS
            ]
            if row_idx is None:
                ws.append(values)
            else:
                for c, val in enumerate(values, start=1):
                    ws.cell(row_idx, c).value = val
            self._save_workbook_atomically(wb)

    def _issue_token(self, identity: str) -> str:
        raw_id = _norm_identity(identity)
        payload = f"{raw_id}|{int(time.time())}|{secrets.token_hex(8)}"
        sig = hmac.new(self.secret_key, payload.encode("utf-8"), hashlib.sha256).hexdigest()[:24]
        token = base64.urlsafe_b64encode(f"{payload}|{sig}".encode("utf-8")).decode("ascii")
        self.sessions[token] = raw_id
        return token

    def verify_token(self, token: Optional[str]) -> Optional[dict[str, Any]]:
        if not token:
            return None
        if token in self.sessions:
            return self._find_user(self.sessions[token])
        try:
            decoded = base64.urlsafe_b64decode(token.encode("ascii")).decode("utf-8")
            parts = decoded.split("|")
            if len(parts) != 4:
                return None
            raw_id, ts, nonce, sig = parts
            expected = hmac.new(self.secret_key, f"{raw_id}|{ts}|{nonce}".encode("utf-8"), hashlib.sha256).hexdigest()[:24]
            if hmac.compare_digest(expected, sig):
                return self._find_user(raw_id)
        except Exception:
            return None
        return None

    def _to_profile(self, rec: dict[str, Any]) -> AuthUserProfile:
        raw_loc = str(rec.get("raw_location") or "").strip()
        loc = resolve_location(
            LocationInput(
                location=raw_loc or None,
                country=None if raw_loc else (str(rec.get("country") or "") or None),
                region=None if raw_loc else (str(rec.get("subregion") or "") or None),
            )
        )
        return AuthUserProfile(
            user_id=str(rec["user_id"]),
            name=str(rec["name"]),
            identity=str(rec["identity"]),
            email=str(rec.get("email") or "") or None,
            auth_provider=str(rec.get("auth_provider") or "password"),
            totp_enabled=str(rec.get("totp_enabled")).lower() in ("true", "1", "yes"),
            location=loc,
            created_at=str(rec.get("created_at") or ""),
        )

    def _crops_preview(self, loc: LocationResolution) -> Optional[dict[str, Any]]:
        if not loc.resolved:
            return None
        return db_service.list_crops_by_location(loc)

    def register(self, req: RegisterRequest) -> AuthResponse:
        if not _is_valid_identity(req.identity):
            return AuthResponse(
                status="error",
                message="Enter a valid 10-15 digit mobile number or email address.",
            )

        norm_id = _norm_identity(req.identity)
        if self._find_user(norm_id):
            return AuthResponse(status="error", message="An account with this email or mobile already exists.")

        if req.auth_provider == "password" and (not req.password or len(req.password) < 6):
            return AuthResponse(status="error", message="Password must be at least 6 characters.")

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
            return AuthResponse(
                status="location_required",
                needs_location_prompt=True,
                message=loc.prompt_message or "Please provide your location to sign up.",
            )

        totp_secret = generate_totp_secret() if req.enable_google_authenticator else ""
        now_iso = datetime.now().isoformat(timespec="seconds")
        email_val = norm_id if "@" in norm_id else ""
        rec = {
            "user_id": f"USR-{uuid.uuid4().hex[:8].upper()}",
            "name": req.name.strip(),
            "identity": norm_id,
            "email": email_val,
            "auth_provider": req.auth_provider,
            "password_hash": _hash_password(req.password) if req.password else "",
            "totp_secret": totp_secret,
            "totp_enabled": bool(req.enable_google_authenticator),
            "raw_location": loc.raw_input or f"{loc.subregion}, {loc.country}",
            "country": loc.country or "",
            "subregion": loc.subregion or "",
            "is_indian_subcontinent": bool(loc.is_indian_subcontinent),
            "created_at": now_iso,
            "last_login_at": now_iso,
        }
        self._upsert_user(rec)
        token = self._issue_token(norm_id)
        profile = self._to_profile(rec)

        totp_setup = None
        if totp_secret:
            totp_setup = {
                "secret": totp_secret,
                "formatted_secret": " ".join(totp_secret[i : i + 4] for i in range(0, len(totp_secret), 4)),
                "otpauth_uri": build_otpauth_uri(totp_secret, norm_id),
                "issuer": "FarmCare",
                "account": norm_id,
            }

        return AuthResponse(
            status="ok",
            message=f"Account created for {loc.country} ({loc.subregion}).",
            access_token=token,
            user=profile,
            totp_setup=totp_setup,
            filtered_crops_preview=self._crops_preview(loc),
        )

    def login(self, req: LoginRequest) -> AuthResponse:
        rec = self._find_user(req.identity)
        if not rec:
            return AuthResponse(status="error", message="Account not found. Please create an account or sign in with Gmail.")

        # Verify credentials: either password or Google Authenticator TOTP
        password_ok = bool(req.password and _verify_password(req.password, str(rec.get("password_hash") or "")))
        totp_enabled = str(rec.get("totp_enabled")).lower() in ("true", "1", "yes")
        totp_secret = str(rec.get("totp_secret") or "")

        if req.password and not password_ok:
            return AuthResponse(status="error", message="Invalid password.")

        if not req.password and not (totp_enabled and req.totp_code):
            return AuthResponse(status="error", message="Enter your password or 6-digit Google Authenticator code.")

        if totp_enabled:
            if not req.totp_code:
                return AuthResponse(
                    status="totp_required",
                    requires_totp=True,
                    message="Enter the 6-digit code from Google Authenticator to complete login.",
                )
            if not verify_totp(totp_secret, req.totp_code):
                return AuthResponse(
                    status="error",
                    requires_totp=True,
                    message="Invalid or expired Google Authenticator 6-digit code.",
                )

        return self._finalize_login_with_location(rec, req.location, req.country, req.region, req.latitude, req.longitude)

    def gmail_auth(self, req: GmailAuthRequest) -> AuthResponse:
        email = req.gmail.strip().lower()
        # Extract identity from optional Google ID token JWT payload if provided
        display_name = (req.name or "").strip()
        if req.google_id_token and "." in req.google_id_token:
            try:
                parts = req.google_id_token.split(".")
                pad = "=" * (-len(parts[1]) % 4)
                claims = json.loads(base64.urlsafe_b64decode(parts[1] + pad).decode("utf-8"))
                if claims.get("email"):
                    email = str(claims["email"]).strip().lower()
                if claims.get("name") and not display_name:
                    display_name = str(claims["name"]).strip()
            except Exception:
                pass

        if not _is_gmail(email):
            return AuthResponse(status="error", message="Please enter a valid @gmail.com address.")

        rec = self._find_user(email)
        if not rec:
            # New Gmail user -> require location before creating account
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
                return AuthResponse(
                    status="location_required",
                    needs_location_prompt=True,
                    message="Please provide your location (or click Detect GPS) to complete Gmail sign-up.",
                )
            now_iso = datetime.now().isoformat(timespec="seconds")
            inferred_name = display_name or email.split("@")[0].replace(".", " ").title()
            rec = {
                "user_id": f"USR-{uuid.uuid4().hex[:8].upper()}",
                "name": inferred_name,
                "identity": email,
                "email": email,
                "auth_provider": "gmail",
                "password_hash": "",
                "totp_secret": "",
                "totp_enabled": False,
                "raw_location": loc.raw_input or f"{loc.subregion}, {loc.country}",
                "country": loc.country or "",
                "subregion": loc.subregion or "",
                "is_indian_subcontinent": bool(loc.is_indian_subcontinent),
                "created_at": now_iso,
                "last_login_at": now_iso,
            }
            self._upsert_user(rec)
            token = self._issue_token(email)
            profile = self._to_profile(rec)
            return AuthResponse(
                status="ok",
                message=f"Signed up via Gmail for {loc.country} ({loc.subregion}).",
                access_token=token,
                user=profile,
                filtered_crops_preview=self._crops_preview(loc),
            )

        # Existing Gmail user
        totp_enabled = str(rec.get("totp_enabled")).lower() in ("true", "1", "yes")
        if totp_enabled:
            if not req.totp_code:
                return AuthResponse(
                    status="totp_required",
                    requires_totp=True,
                    message="Google Authenticator is enabled on this Gmail account. Enter your 6-digit code.",
                )
            if not verify_totp(str(rec.get("totp_secret") or ""), req.totp_code):
                return AuthResponse(
                    status="error",
                    requires_totp=True,
                    message="Invalid or expired Google Authenticator 6-digit code.",
                )

        return self._finalize_login_with_location(rec, req.location, req.country, req.region, req.latitude, req.longitude)

    def _finalize_login_with_location(
        self,
        rec: dict[str, Any],
        location: Optional[str],
        country: Optional[str],
        region: Optional[str],
        latitude: Optional[float],
        longitude: Optional[float],
    ) -> AuthResponse:
        # Check if user supplied an updated location during login
        if any(v is not None and str(v).strip() != "" for v in (location, country, region, latitude, longitude)):
            loc = resolve_location(
                LocationInput(
                    location=location,
                    country=country,
                    region=region,
                    latitude=latitude,
                    longitude=longitude,
                )
            )
            if loc.resolved:
                rec["raw_location"] = loc.raw_input or f"{loc.subregion}, {loc.country}"
                rec["country"] = loc.country or ""
                rec["subregion"] = loc.subregion or ""
                rec["is_indian_subcontinent"] = bool(loc.is_indian_subcontinent)
        else:
            loc = resolve_location(
                LocationInput(
                    location=str(rec.get("raw_location") or "") or None,
                    country=str(rec.get("country") or "") or None,
                    region=str(rec.get("subregion") or "") or None,
                )
            )

        if loc.needs_location_prompt:
            return AuthResponse(
                status="location_required",
                needs_location_prompt=True,
                message="Please provide your location to continue logging in.",
            )

        rec["last_login_at"] = datetime.now().isoformat(timespec="seconds")
        self._upsert_user(rec)
        token = self._issue_token(str(rec["identity"]))
        profile = self._to_profile(rec)
        return AuthResponse(
            status="ok",
            message=f"Signed in ({profile.auth_provider}) for {loc.country} ({loc.subregion}).",
            access_token=token,
            user=profile,
            filtered_crops_preview=self._crops_preview(loc),
        )

    def setup_totp_for_user(self, identity: str) -> dict[str, Any]:
        rec = self._find_user(identity)
        if not rec:
            raise ValueError("User not found")
        secret = str(rec.get("totp_secret") or "") or generate_totp_secret()
        rec["totp_secret"] = secret
        self._upsert_user(rec)
        return {
            "identity": rec["identity"],
            "secret": secret,
            "formatted_secret": " ".join(secret[i : i + 4] for i in range(0, len(secret), 4)),
            "otpauth_uri": build_otpauth_uri(secret, str(rec["identity"])),
            "totp_enabled": str(rec.get("totp_enabled")).lower() in ("true", "1", "yes"),
        }

    def enable_totp_for_user(self, identity: str, code: str) -> AuthResponse:
        rec = self._find_user(identity)
        if not rec:
            return AuthResponse(status="error", message="User not found.")
        secret = str(rec.get("totp_secret") or "")
        if not secret:
            return AuthResponse(status="error", message="Initialize Google Authenticator setup first.")
        if not verify_totp(secret, code):
            return AuthResponse(status="error", message="Invalid 6-digit code. Check device clock and retry.")
        rec["totp_enabled"] = True
        self._upsert_user(rec)
        return AuthResponse(
            status="ok",
            message="Google Authenticator 2FA enabled on your account.",
            user=self._to_profile(rec),
        )

    def update_user_location(self, identity: str, loc_input: LocationInput) -> AuthResponse:
        rec = self._find_user(identity)
        if not rec:
            return AuthResponse(status="error", message="User not found.")
        loc = resolve_location(loc_input)
        if loc.needs_location_prompt:
            return AuthResponse(
                status="location_required",
                needs_location_prompt=True,
                message=loc.prompt_message or "Please enter a valid location.",
            )
        rec["raw_location"] = loc.raw_input or f"{loc.subregion}, {loc.country}"
        rec["country"] = loc.country or ""
        rec["subregion"] = loc.subregion or ""
        rec["is_indian_subcontinent"] = bool(loc.is_indian_subcontinent)
        self._upsert_user(rec)
        return AuthResponse(
            status="ok",
            message=f"Location updated to {loc.country} ({loc.subregion}).",
            user=self._to_profile(rec),
            filtered_crops_preview=self._crops_preview(loc),
        )


auth_service = AuthService()
