"""FastAPI application entry point for the Plant Care Reminder Backend & Frontend."""

from __future__ import annotations

from contextlib import asynccontextmanager
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from app.config import FRONTEND_DIR
from app.routers import auth, datasets, plants, reminders
from app.services.excel_db_service import db_service


@asynccontextmanager
async def lifespan(_: FastAPI):
    db_service.ensure_loaded()
    yield


app = FastAPI(
    title="FarmCare — Plant Care Reminder API",
    description=(
        "Microsoft Excel-backed plant & crop care reminder backend connected to the FarmCare frontend. "
        "Supports user signup/login (Password, Gmail, Google Authenticator 2FA) with location resolution "
        "(Indian Subcontinent & global comparison), timely notifications for watering, fertilizing, pruning & IPM remedies, "
        "and downloadable Excel (.xlsx) and PDF (.pdf) reports."
    ),
    version="1.1.0",
    lifespan=lifespan,
)

# Enable CORS so externally served frontends can also communicate with this backend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(auth.router)
app.include_router(plants.router)
app.include_router(reminders.router)
app.include_router(datasets.router)


@app.get("/health", tags=["Health"])
def health_check() -> dict:
    db_service.ensure_loaded()
    return {
        "status": "healthy",
        "excel_database_loaded": True,
        "sheets": {k: len(v) for k, v in db_service.sheets.items()},
    }


# Serve the connected FarmCare frontend at / and Clerk OAuth SPA paths
if FRONTEND_DIR.exists():
    @app.get("/sso-callback", include_in_schema=False)
    @app.get("/sso-callback/{rest:path}", include_in_schema=False)
    @app.get("/login", include_in_schema=False)
    @app.get("/login/{rest:path}", include_in_schema=False)
    @app.get("/register", include_in_schema=False)
    @app.get("/register/{rest:path}", include_in_schema=False)
    def serve_spa_auth_routes(rest: str = "") -> FileResponse:
        if rest and "." in rest.split("/")[-1]:
            candidate = FRONTEND_DIR / rest
            if candidate.is_file() and candidate.resolve().is_relative_to(FRONTEND_DIR.resolve()):
                return FileResponse(candidate)
            raise HTTPException(status_code=404, detail="Asset not found")
        return FileResponse(FRONTEND_DIR / "index.html")

    app.mount("/", StaticFiles(directory=str(FRONTEND_DIR), html=True), name="frontend")
