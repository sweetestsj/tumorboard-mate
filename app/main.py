"""FastAPI backend for TumorBoard Mate (100% offline, localhost-only)."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Optional

import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from pydantic import ValidationError

from app import __version__
from app.client_pptx_engine import generate_client_deck
from app.client_sample_data import get_client_sample_deck
from app.image_utils import SUPPORTED_EXTENSIONS, image_to_preview_png
from app.models import DeckRequest, FreeTextDeckRequest
from app.pptx_engine import generate_deck
from app.sample_data import get_sample_deck
from app.schedule_importer import SUPPORTED_SCHEDULE_EXTENSIONS, parse_schedule_bytes
from app.text_parser import parse_deck_to_slides
from app.themes import DEFAULT_THEME_ID, THEMES

BASE_DIR = Path(__file__).resolve().parent.parent
STATIC_INDEX_PATH = BASE_DIR / "static" / "index.html"

STRICT_CSP = (
    "default-src 'self'; "
    "script-src 'self' 'unsafe-inline'; "
    "style-src 'self' 'unsafe-inline'; "
    "img-src 'self' data: blob:; "
    "connect-src 'self'; "
    "font-src 'self'; "
    "object-src 'none'; "
    "frame-ancestors 'none'; "
    "base-uri 'self'"
)

PPTX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.presentationml.presentation"
)

app = FastAPI(
    title="TumorBoard Mate",
    version=__version__,
    docs_url=None,
    redoc_url=None,
    openapi_url=None,
)


@app.middleware("http")
async def add_security_headers(request: Request, call_next):
    """Attach strict offline CSP and privacy/security headers to every response."""
    response = await call_next(request)
    response.headers["Content-Security-Policy"] = STRICT_CSP
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    if request.url.path.startswith("/api/"):
        response.headers["Cache-Control"] = "no-store"
    return response


@app.get("/", include_in_schema=False)
async def serve_index():
    """Serve the single-page offline frontend."""
    if not STATIC_INDEX_PATH.is_file():
        raise HTTPException(
            status_code=404,
            detail="Frontend file static/index.html was not found.",
        )
    return FileResponse(STATIC_INDEX_PATH, media_type="text/html; charset=utf-8")


@app.get("/api/health")
async def health_check():
    """Local health check confirming offline operation."""
    return {"status": "ok", "offline": True, "version": __version__}


@app.get("/api/themes")
async def list_themes():
    """Return available clinical color themes."""
    return {
        "default": DEFAULT_THEME_ID,
        "themes": [theme.to_dict() for theme in THEMES.values()],
    }


@app.get("/api/sample-cases")
async def sample_cases():
    """Return realistic de-identified breast pathology sample cases."""
    return JSONResponse(content=get_sample_deck())


@app.post("/api/preview-image")
async def preview_image(file: UploadFile = File(...)):
    """Decode an uploaded microscopy image (TIFF/PNG/JPEG/WEBP) in memory to PNG preview."""
    filename = (file.filename or "image").strip()
    ext = Path(filename).suffix.lower()
    if ext and ext not in SUPPORTED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=(
                f"Unsupported file extension '{ext}'. "
                "Please upload TIFF (.tif/.tiff), PNG, JPEG, or WEBP."
            ),
        )

    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="Uploaded image file is empty.")

    try:
        result = image_to_preview_png(raw_bytes)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(
            status_code=400, detail=f"Failed to process image: {exc}"
        ) from exc

    return {
        "filename": filename,
        "width": result["width"],
        "height": result["height"],
        "format": result["format"],
        "preview_data_url": result["preview_data_url"],
    }


@app.post("/api/import-schedule")
async def import_schedule(file: UploadFile = File(...)):
    """Import de-identified pathology cases from an Excel (.xlsx) or Word (.docx) schedule."""
    filename = (file.filename or "schedule").strip()
    ext = Path(filename).suffix.lower()
    if ext not in SUPPORTED_SCHEDULE_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=(
                f"Unsupported schedule format '{ext or 'unknown'}'. "
                "Please upload an Excel (.xlsx) or Word (.docx) file."
            ),
        )

    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="Uploaded schedule file is empty.")

    try:
        result = parse_schedule_bytes(filename, raw_bytes)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(
            status_code=400, detail=f"Failed to parse schedule file: {exc}"
        ) from exc

    return JSONResponse(content=result)


def _safe_filename(title: str, date_str: str) -> str:
    base = re.sub(r"[^A-Za-z0-9_-]+", "_", (title or "TumorBoard").strip()).strip("_")
    base = base[:50] or "TumorBoard"
    date_part = re.sub(r"[^0-9A-Za-z_-]+", "", (date_str or "").strip())
    if date_part:
        return f"{base}_{date_part}.pptx"
    return f"{base}.pptx"


@app.post("/api/generate-pptx")
async def generate_pptx(
    deck_json: str = Form(...),
    template_file: Optional[UploadFile] = File(None),
):
    """Generate a 16:9 PowerPoint deck from validated JSON and optional hospital .pptx template."""
    try:
        parsed_json = json.loads(deck_json)
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=f"Invalid deck JSON: {exc}") from exc

    try:
        deck_request = DeckRequest.model_validate(parsed_json)
    except ValidationError as exc:
        raise HTTPException(status_code=422, detail=exc.errors()) from exc

    template_bytes: bytes | None = None
    if template_file is not None and (template_file.filename or "").strip():
        t_ext = Path(template_file.filename).suffix.lower()
        if t_ext and t_ext != ".pptx":
            raise HTTPException(
                status_code=400,
                detail="Hospital template must be a PowerPoint (.pptx) file.",
            )
        template_bytes = await template_file.read()
        if not template_bytes:
            template_bytes = None

    try:
        pptx_bytes = generate_deck(deck_request, template_bytes=template_bytes)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Failed to generate PowerPoint presentation: {exc}",
        ) from exc

    filename = _safe_filename(deck_request.conference.title, deck_request.conference.date)
    return Response(
        content=pptx_bytes,
        media_type=PPTX_CONTENT_TYPE,
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
        },
    )


@app.get("/api/client-sample-cases")
async def client_sample_cases():
    """Return realistic de-identified multi-block pathology sample cases."""
    return JSONResponse(content=get_client_sample_deck())


@app.post("/api/parse-deck")
async def parse_deck(payload: FreeTextDeckRequest):
    """Parse free-text breast pathology blocks deterministically into slide previews."""
    return JSONResponse(content=parse_deck_to_slides(payload))


@app.post("/api/generate-client-pptx")
async def generate_client_pptx(
    deck_json: str = Form(...),
    template_file: Optional[UploadFile] = File(None),
):
    """Generate an exact client-format 16:9 PowerPoint deck from pasted pathology text."""
    try:
        parsed_json = json.loads(deck_json)
    except json.JSONDecodeError as exc:
        raise HTTPException(status_code=400, detail=f"Invalid deck JSON: {exc}") from exc

    try:
        deck_request = FreeTextDeckRequest.model_validate(parsed_json)
    except ValidationError as exc:
        raise HTTPException(status_code=422, detail=exc.errors()) from exc

    template_bytes: bytes | None = None
    if template_file is not None and (template_file.filename or "").strip():
        t_ext = Path(template_file.filename).suffix.lower()
        if t_ext and t_ext != ".pptx":
            raise HTTPException(
                status_code=400,
                detail="Hospital template must be a PowerPoint (.pptx) file.",
            )
        template_bytes = await template_file.read()
        if not template_bytes:
            template_bytes = None

    try:
        pptx_bytes = generate_client_deck(deck_request, template_bytes=template_bytes)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Failed to generate PowerPoint presentation: {exc}",
        ) from exc

    filename = _safe_filename(deck_request.conference.title, deck_request.conference.date)
    return Response(
        content=pptx_bytes,
        media_type=PPTX_CONTENT_TYPE,
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
        },
    )


if __name__ == "__main__":
    uvicorn.run("app.main:app", host="127.0.0.1", port=7964)
