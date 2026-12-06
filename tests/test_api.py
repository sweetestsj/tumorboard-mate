"""API, security header, and offline hygiene tests for TumorBoard Mate."""

from __future__ import annotations

import io
import json
import re
from pathlib import Path

from fastapi.testclient import TestClient
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from app.main import PPTX_CONTENT_TYPE, STATIC_INDEX_PATH, app
from app.models import DeckRequest, FreeTextDeckRequest

client = TestClient(app)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _make_rgb_tiff_bytes(size: tuple[int, int] = (200, 140)) -> bytes:
    img = Image.new("RGB", size, (190, 130, 170))
    buf = io.BytesIO()
    img.save(buf, format="TIFF")
    return buf.getvalue()


def _make_16bit_tiff_bytes(size: tuple[int, int] = (160, 110)) -> bytes:
    img = Image.new("I;16", size)
    w, h = size
    img.putdata([int((x / max(1, w - 1)) * 50000) for _ in range(h) for x in range(w)])
    buf = io.BytesIO()
    img.save(buf, format="TIFF")
    return buf.getvalue()


def _make_hospital_template_bytes() -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.slide_master.name = "City Medical Center Master"

    scratch = Presentation()
    scratch_slide = scratch.slides.add_slide(scratch.slide_layouts[6])
    marker = scratch_slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(0.1), Inches(2.0), Inches(0.25)
    )
    marker.name = "CMC_MASTER_WATERMARK"
    prs.slide_master.shapes._spTree.append(marker._element)

    intro = prs.slides.add_slide(prs.slide_layouts[6])
    tb = intro.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(5.0), Inches(1.0))
    tb.text_frame.text = "CITY MEDICAL CENTER INTRO"

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Endpoints & Security Headers
# ---------------------------------------------------------------------------


def test_root_returns_html_with_strict_offline_csp_headers():
    """GET / serves the HTML frontend with strict offline CSP and privacy headers."""
    resp = client.get("/")
    assert resp.status_code == 200
    assert "text/html" in resp.headers.get("content-type", "")
    assert "tumorboard-mate" in resp.text.lower()

    csp = resp.headers.get("content-security-policy", "")
    assert "default-src 'self'" in csp
    assert "connect-src 'self'" in csp
    assert resp.headers.get("x-content-type-options") == "nosniff"
    assert resp.headers.get("referrer-policy") == "no-referrer"


def test_health_endpoint():
    """GET /api/health returns offline ok status and Cache-Control: no-store."""
    resp = client.get("/api/health")
    assert resp.status_code == 200
    assert resp.headers.get("cache-control") == "no-store"
    data = resp.json()
    assert data["status"] == "ok"
    assert data["offline"] is True
    assert "version" in data


def test_themes_endpoint_returns_all_four_themes():
    """GET /api/themes returns all 4 clinical themes."""
    resp = client.get("/api/themes")
    assert resp.status_code == 200
    data = resp.json()
    assert data["default"] == "clinical_navy"
    theme_ids = {t["id"] for t in data["themes"]}
    assert theme_ids == {
        "clinical_navy",
        "surgical_teal",
        "academic_burgundy",
        "neutral_slate",
    }


def test_sample_cases_endpoint_returns_valid_deck_request():
    """GET /api/sample-cases returns a valid DeckRequest with 3 cases and embedded data URLs."""
    resp = client.get("/api/sample-cases")
    assert resp.status_code == 200
    payload = resp.json()

    deck = DeckRequest.model_validate(payload)
    assert len(deck.cases) == 3
    for case in deck.cases:
        assert case.primary_diagnosis.strip() != ""
        assert len(case.photos) >= 2
        for photo in case.photos:
            assert photo.image_data_url.startswith("data:image/png;base64,")


def test_preview_image_tiff_and_16bit_tiff_and_invalid():
    """POST /api/preview-image decodes 8-bit and 16-bit TIFFs and rejects invalid uploads."""
    # Standard 8-bit RGB TIFF
    tif_bytes = _make_rgb_tiff_bytes((200, 140))
    resp = client.post(
        "/api/preview-image",
        files={"file": ("slide_he_10x.tif", tif_bytes, "image/tiff")},
    )
    assert resp.status_code == 200
    body = resp.json()
    assert body["width"] == 200
    assert body["height"] == 140
    assert body["format"] == "TIFF"
    assert body["preview_data_url"].startswith("data:image/png;base64,")

    # 16-bit grayscale TIFF
    tif16_bytes = _make_16bit_tiff_bytes((160, 110))
    resp16 = client.post(
        "/api/preview-image",
        files={"file": ("microscope_16bit.tiff", tif16_bytes, "image/tiff")},
    )
    assert resp16.status_code == 200
    body16 = resp16.json()
    assert body16["width"] == 160
    assert body16["height"] == 110
    assert body16["format"] == "TIFF"
    assert body16["preview_data_url"].startswith("data:image/png;base64,")

    # Invalid file extension -> 400
    bad_ext = client.post(
        "/api/preview-image",
        files={"file": ("notes.txt", b"not an image", "text/plain")},
    )
    assert bad_ext.status_code == 400

    # Corrupted bytes with valid extension -> 400
    corrupt = client.post(
        "/api/preview-image",
        files={"file": ("corrupt.tif", b"definitely not valid tiff bytes", "image/tiff")},
    )
    assert corrupt.status_code == 400


def test_generate_pptx_without_template():
    """POST /api/generate-pptx with sample cases returns a valid downloadable .pptx."""
    sample_payload = client.get("/api/sample-cases").json()
    resp = client.post(
        "/api/generate-pptx",
        data={"deck_json": json.dumps(sample_payload)},
    )
    assert resp.status_code == 200
    assert resp.headers.get("content-type") == PPTX_CONTENT_TYPE
    cd = resp.headers.get("content-disposition", "")
    assert "attachment" in cd
    assert ".pptx" in cd

    prs = Presentation(io.BytesIO(resp.content))
    assert len(prs.slides) == 7


def test_generate_pptx_with_hospital_template():
    """POST /api/generate-pptx with an uploaded template preserves master and existing slide."""
    sample_payload = client.get("/api/sample-cases").json()
    template_bytes = _make_hospital_template_bytes()

    resp = client.post(
        "/api/generate-pptx",
        data={"deck_json": json.dumps(sample_payload)},
        files={
            "template_file": (
                "hospital_template.pptx",
                template_bytes,
                PPTX_CONTENT_TYPE,
            )
        },
    )
    assert resp.status_code == 200
    assert resp.headers.get("content-type") == PPTX_CONTENT_TYPE

    prs = Presentation(io.BytesIO(resp.content))
    assert prs.slide_master.name == "City Medical Center Master"
    assert "CMC_MASTER_WATERMARK" in [s.name for s in prs.slide_master.shapes]
    # 1 existing intro slide + 7 generated slides = 8 slides
    assert len(prs.slides) == 8
    first_slide_text = "\n".join(
        s.text_frame.text for s in prs.slides[0].shapes if s.has_text_frame
    )
    assert "CITY MEDICAL CENTER INTRO" in first_slide_text


def test_generate_pptx_phase2_payload():
    """POST /api/generate-pptx handles combined layout, header/footer slots, and annotations."""
    sample_payload = client.get("/api/sample-cases").json()
    sample_payload["conference"]["layout_mode"] = "combined"
    sample_payload["conference"]["include_title_slide"] = False
    sample_payload["conference"]["header_text"] = "CONFIDENTIAL — BREAST TUMOR BOARD"
    sample_payload["conference"]["footer_text"] = "Dept of Pathology • Conference Use Only"

    # Attach arrow, circle, and text annotations to the first case's first photo
    sample_payload["cases"][0]["photos"][0]["annotations"] = [
        {
            "id": "a1",
            "type": "arrow",
            "x1": 0.2,
            "y1": 0.2,
            "x2": 0.55,
            "y2": 0.5,
            "text": "LVI",
            "color": "#FACC15",
            "stroke_width": 3.0,
        },
        {
            "id": "a2",
            "type": "circle",
            "x1": 0.6,
            "y1": 0.6,
            "x2": 0.85,
            "y2": 0.85,
            "text": "DCIS",
            "color": "#EF4444",
            "stroke_width": 3.0,
        },
        {
            "id": "a3",
            "type": "text",
            "x1": 0.1,
            "y1": 0.85,
            "x2": 0.1,
            "y2": 0.85,
            "text": "Mitotic figure",
            "color": "#38BDF8",
            "stroke_width": 2.5,
        },
    ]

    resp = client.post(
        "/api/generate-pptx",
        data={"deck_json": json.dumps(sample_payload)},
    )
    assert resp.status_code == 200
    assert resp.headers.get("content-type") == PPTX_CONTENT_TYPE

    prs = Presentation(io.BytesIO(resp.content))
    # Compute expected slides: 1 combined slide per case + ceil((n_photos - 2) / 4) spillover slides
    expected_slides = sum(
        1 + (max(0, len(c["photos"]) - 2) + 3) // 4
        for c in sample_payload["cases"]
    )
    assert len(prs.slides) == expected_slides
    assert sum(1 for slide in prs.slides if any(s.has_table for s in slide.shapes)) == len(
        sample_payload["cases"]
    )

    for slide in prs.slides:
        slide_text = "\n".join(
            s.text_frame.text for s in slide.shapes if s.has_text_frame
        )
        assert "CONFIDENTIAL — BREAST TUMOR BOARD" in slide_text
        assert "Dept of Pathology • Conference Use Only" in slide_text


# ---------------------------------------------------------------------------
# Offline Hygiene on static/index.html
# ---------------------------------------------------------------------------


def test_static_index_offline_hygiene():
    """static/index.html contains zero external http:// or https:// URLs and has required modals."""
    html_path = Path(STATIC_INDEX_PATH)
    assert html_path.is_file(), f"Missing frontend file at {html_path}"
    content = html_path.read_text(encoding="utf-8")

    # Find all http:// or https:// URLs
    urls = re.findall(r"https?://[^\s\"'<>()]+", content, flags=re.IGNORECASE)
    # Exclude standard XML/SVG namespace if present
    external_urls = [u for u in urls if u.rstrip("/") != "http://www.w3.org/2000/svg"]
    assert external_urls == [], f"Found external URLs in static/index.html: {external_urls}"

    # Verify required modal IDs are present
    for modal_id in ("annoModal", "previewModal", "copyTextModal"):
        assert f'id="{modal_id}"' in content, f"Missing modal id='{modal_id}' in static/index.html"


# ---------------------------------------------------------------------------
# Phase 3: Client-Format Free-Text Multi-Block Endpoints
# ---------------------------------------------------------------------------


def test_client_sample_cases_endpoint_returns_valid_free_text_deck():
    """GET /api/client-sample-cases returns a valid FreeTextDeckRequest with cancer + high-risk cases."""
    resp = client.get("/api/client-sample-cases")
    assert resp.status_code == 200
    assert resp.headers.get("cache-control") == "no-store"

    deck = FreeTextDeckRequest.model_validate(resp.json())
    categories = {c.category for c in deck.cases}
    assert "cancer" in categories
    assert "high_risk" in categories
    assert all(len(c.text_blocks) >= 1 for c in deck.cases)


def test_parse_deck_endpoint_returns_slides_and_summary():
    """POST /api/parse-deck returns structured slides and summary counts."""
    sample_payload = client.get("/api/client-sample-cases").json()
    resp = client.post("/api/parse-deck", json=sample_payload)
    assert resp.status_code == 200
    assert resp.headers.get("cache-control") == "no-store"

    data = resp.json()
    assert "slides" in data and isinstance(data["slides"], list)
    assert "summary" in data
    summary = data["summary"]
    assert summary["cancer_cases"] == 2
    assert summary["high_risk_cases"] == 1
    assert summary["total_slides"] == len(data["slides"])
    assert summary["total_slides"] >= 6


def test_generate_client_pptx_endpoint_and_edited_slides_preserved():
    """POST /api/generate-client-pptx returns a valid .pptx and preserves user edited_slides text."""
    sample_payload = client.get("/api/client-sample-cases").json()
    parsed = client.post("/api/parse-deck", json=sample_payload).json()

    resp = client.post(
        "/api/generate-client-pptx",
        data={"deck_json": json.dumps(sample_payload)},
    )
    assert resp.status_code == 200
    assert resp.headers.get("content-type") == PPTX_CONTENT_TYPE
    cd = resp.headers.get("content-disposition", "")
    assert "attachment" in cd
    assert ".pptx" in cd

    prs = Presentation(io.BytesIO(resp.content))
    assert len(prs.slides) == parsed["summary"]["total_slides"]

    # Now supply user-edited plain_text on Case 1 and verify it appears inside exported .pptx
    custom_marker = "PATHOLOGIST_CUSTOM_EDIT_VERIFIED_2026"
    sample_payload["cases"][0]["edited_slides"] = [
        {
            "slide_number": 2,
            "kind": "case_summary",
            "case_id": sample_payload["cases"][0]["id"],
            "header": "CASE 1 – ES",
            "bullets": [],
            "plain_text": (
                "CASE 1 - ES\n"
                "10/15/26\n"
                "Left breast excisional biopsy:\n"
                f"  • {custom_marker}\n"
            ),
            "photos": [],
        }
    ]
    resp_edited = client.post(
        "/api/generate-client-pptx",
        data={"deck_json": json.dumps(sample_payload)},
    )
    assert resp_edited.status_code == 200
    assert resp_edited.headers.get("content-type") == PPTX_CONTENT_TYPE

    prs_edited = Presentation(io.BytesIO(resp_edited.content))
    all_pptx_text = "\n".join(
        shape.text_frame.text
        for slide in prs_edited.slides
        for shape in slide.shapes
        if shape.has_text_frame
    )
    assert custom_marker in all_pptx_text


