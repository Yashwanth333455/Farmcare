"""Authentication, Gmail Sign-In, Google Authenticator (TOTP), and Location API routes."""

from __future__ import annotations

from typing import Optional
from fastapi import APIRouter, Header, HTTPException, Request, Response

from app.config import CLERK_FRONTEND_API, CLERK_PUBLISHABLE_KEY
from app.models import (
    AuthResponse,
    ClerkSyncRequest,
    GmailAuthRequest,
    LocationInput,
    LoginRequest,
    RegisterRequest,
    TotpVerifyRequest,
)
from app.services.auth_service import auth_service
from app.services.clerk_service import clerk_service

router = APIRouter(prefix="/api/auth", tags=["Authentication & Location"])

SESSION_COOKIE_NAME = "farmcare_session"
SESSION_MAX_AGE_SECONDS = 7 * 24 * 60 * 60


def _extract_bearer(authorization: Optional[str]) -> Optional[str]:
    if not authorization:
        return None
    parts = authorization.strip().split(" ", 1)
    if len(parts) == 2 and parts[0].lower() == "bearer":
        return parts[1].strip()
    return authorization.strip()


def _extract_session_token(request: Request, authorization: Optional[str]) -> Optional[str]:
    return _extract_bearer(authorization) or request.cookies.get(SESSION_COOKIE_NAME)


def _set_session_cookie(response: Response, request: Request, auth_res: AuthResponse) -> AuthResponse:
    if auth_res.status == "ok" and auth_res.access_token:
        is_https = (
            request.url.scheme == "https"
            or request.headers.get("x-forwarded-proto", "").lower() == "https"
        )
        response.set_cookie(
            key=SESSION_COOKIE_NAME,
            value=auth_res.access_token,
            httponly=True,
            samesite="lax",
            secure=is_https,
            max_age=SESSION_MAX_AGE_SECONDS,
            path="/",
        )
    return auth_res


@router.get("/clerk/config")
def get_clerk_config() -> dict:
    """Expose public Clerk publishable key & frontend API URL for the frontend SDK."""
    return {
        "enabled": bool(CLERK_PUBLISHABLE_KEY and CLERK_FRONTEND_API),
        "publishable_key": CLERK_PUBLISHABLE_KEY,
        "frontend_api": CLERK_FRONTEND_API,
    }


@router.post("/clerk/sync", response_model=AuthResponse)
def sync_clerk_user(
    payload: ClerkSyncRequest,
    request: Request,
    response: Response,
    authorization: Optional[str] = Header(default=None),
) -> AuthResponse:
    """Verify Clerk JWT, resolve user's country/location, and sync with Excel DB."""
    token = _extract_bearer(authorization)
    if not token:
        raise HTTPException(status_code=401, detail="Clerk Bearer token required.")
    return _set_session_cookie(response, request, clerk_service.sync_clerk_session(token, payload))


@router.post("/register", response_model=AuthResponse)
def register(payload: RegisterRequest, request: Request, response: Response) -> AuthResponse:
    """Sign up with location resolution and optional Google Authenticator (TOTP) setup."""
    return _set_session_cookie(response, request, auth_service.register(payload))


@router.post("/login", response_model=AuthResponse)
def login(payload: LoginRequest, request: Request, response: Response) -> AuthResponse:
    """Log in via password and/or Google Authenticator 6-digit code, with location resolution."""
    return _set_session_cookie(response, request, auth_service.login(payload))


@router.post("/gmail", response_model=AuthResponse)
def gmail_login_or_signup(payload: GmailAuthRequest, request: Request, response: Response) -> AuthResponse:
    """Sign up or log in with Gmail (@gmail.com / Google ID token), location, and optional Google Authenticator."""
    return _set_session_cookie(response, request, auth_service.gmail_auth(payload))


@router.post("/logout")
def logout(
    request: Request,
    response: Response,
    authorization: Optional[str] = Header(default=None),
) -> dict:
    """Clear HttpOnly session cookie and revoke active server-side session token."""
    token = _extract_session_token(request, authorization)
    if token:
        auth_service.sessions.pop(token, None)
    response.delete_cookie(key=SESSION_COOKIE_NAME, path="/")
    return {"status": "ok"}


@router.post("/totp/setup")
def setup_google_authenticator(
    request: Request,
    authorization: Optional[str] = Header(default=None),
    identity: Optional[str] = None,
) -> dict:
    """Generate/retrieve a Google Authenticator TOTP secret and otpauth:// URI for the signed-in user."""
    user = auth_service.verify_token(_extract_session_token(request, authorization))
    target_id = str(user["identity"]) if user else (identity or "")
    if not target_id:
        raise HTTPException(status_code=401, detail="Authentication required to setup Google Authenticator.")
    try:
        return auth_service.setup_totp_for_user(target_id)
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@router.post("/totp/enable", response_model=AuthResponse)
def enable_google_authenticator(
    payload: TotpVerifyRequest,
    request: Request,
    authorization: Optional[str] = Header(default=None),
) -> AuthResponse:
    """Verify the first 6-digit Google Authenticator code and enable 2FA on the account."""
    user = auth_service.verify_token(_extract_session_token(request, authorization))
    target_id = str(user["identity"]) if user else payload.identity
    return auth_service.enable_totp_for_user(target_id, payload.totp_code)


@router.post("/location", response_model=AuthResponse)
def update_account_location(
    payload: LocationInput,
    request: Request,
    authorization: Optional[str] = Header(default=None),
) -> AuthResponse:
    """Update and resolve the signed-in user's location/country in users.xlsx."""
    user = auth_service.verify_token(_extract_session_token(request, authorization))
    if not user:
        raise HTTPException(status_code=401, detail="Authentication required.")
    return auth_service.update_user_location(str(user["identity"]), payload)


@router.get("/me")
def get_current_user(request: Request, authorization: Optional[str] = Header(default=None)) -> dict:
    """Return the authenticated user profile and resolved country/location."""
    user = auth_service.verify_token(_extract_session_token(request, authorization))
    if not user:
        raise HTTPException(status_code=401, detail="Not authenticated.")
    profile = auth_service._to_profile(user)
    return {"status": "ok", "user": profile.model_dump()}
