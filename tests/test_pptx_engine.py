"""Unit and integration tests for TumorBoard Mate's image processing and PPTX engine."""

from __future__ import annotations

import base64
import io
from typing import List

import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches

from app.image_utils import (
    decode_image_bytes,
    image_to_preview_png,
    prepare_image_for_slot,
    render_annotations_on_image,
)
from app.models import (
    AnnotationItem,
    BiomarkerProfile,
    CaseItem,
    ConferenceSettings,
    DeckRequest,
    PhotomicrographItem,
)
from app.pptx_engine import DEFAULT_SLIDE_HEIGHT, DEFAULT_SLIDE_WIDTH, generate_deck
from app.sample_data import get_sample_deck
from app.themes import THEMES


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _make_image_bytes(
    fmt: str = "PNG",
    size: tuple[int, int] = (200, 150),
    mode: str = "RGB",
    color=(180, 120, 160),
) -> bytes:
    img = Image.new(mode, size, color)
    buf = io.BytesIO()
    img.save(buf, format=fmt)
    return buf.getvalue()


def _make_16bit_tiff_bytes(size: tuple[int, int] = (160, 120), max_val: int = 60000) -> bytes:
    """Create a synthetic 16-bit grayscale ('I;16') TIFF image in memory."""
    img = Image.new("I;16", size)
    w, h = size
    pixels = [int((x / max(1, w - 1)) * max_val) for _ in range(h) for x in range(w)]
    img.putdata(pixels)
    buf = io.BytesIO()
    img.save(buf, format="TIFF")
    return buf.getvalue()


def _make_multipage_tiff_bytes(size: tuple[int, int] = (120, 90)) -> bytes:
    """Create a 2-frame multi-page TIFF in memory (frame 0 red, frame 1 blue)."""
    frame0 = Image.new("RGB", size, (220, 40, 40))
    frame1 = Image.new("RGB", size, (40, 40, 220))
    buf = io.BytesIO()
    frame0.save(buf, format="TIFF", save_all=True, append_images=[frame1])
    return buf.getvalue()


def _bytes_to_data_url(raw: bytes, mime: str = "image/png") -> str:
    return f"data:{mime};base64,{base64.b64encode(raw).decode('ascii')}"


def _slide_all_text(slide) -> str:
    """Extract all text from text frames and tables on a slide."""
    parts: List[str] = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            parts.append(shape.text_frame.text)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
    return "\n".join(parts)


def _slide_pictures(slide):
    return [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]


def _make_synthetic_hospital_template() -> bytes:
    """Build a synthetic 16:9 hospital .pptx template with custom master & intro slide."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    master = prs.slide_master
    master.name = "Memorial Hospital Oncology Master"

    # python-pptx MasterShapes doesn't expose add_shape directly; build a shape on a
    # scratch slide and move its XML element into the slide master's spTree.
    scratch = Presentation()
    scratch_slide = scratch.slides.add_slide(scratch.slide_layouts[6])
    badge = scratch_slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(0.1), Inches(2.4), Inches(0.25)
    )
    badge.name = "HOSPITAL_MASTER_LOGO_SHAPE"
    badge.text_frame.text = "MEMORIAL HOSPITAL"
    master.shapes._spTree.append(badge._element)

    blank_layout = prs.slide_layouts[6]
    intro_slide = prs.slides.add_slide(blank_layout)
    tb = intro_slide.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(6.0), Inches(1.0))
    tb.text_frame.text = "EXISTING HOSPITAL COVER SLIDE"

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Multi-case sample deck generation
# ---------------------------------------------------------------------------


def test_sample_deck_generation_and_dimensions():
    """Sample deck produces a valid 16:9 .pptx with title + per-case summary & photo slides."""
    deck_request = DeckRequest.model_validate(get_sample_deck())
    pptx_bytes = generate_deck(deck_request)

    assert len(pptx_bytes) > 10_000
    prs = Presentation(io.BytesIO(pptx_bytes))

    # 1 title slide + 3 cases * (1 summary + 1 photomicrograph slide) = 7 slides
    assert len(prs.slides) == 7
    assert prs.slide_width == DEFAULT_SLIDE_WIDTH
    assert prs.slide_height == DEFAULT_SLIDE_HEIGHT
    aspect_ratio = prs.slide_width / prs.slide_height
    assert pytest.approx(aspect_ratio, rel=1e-3) == 16.0 / 9.0

    # Verify title slide content
    title_text = _slide_all_text(prs.slides[0])
    assert "Multidisciplinary Breast Tumor Board" in title_text
    assert "3 Cases Scheduled for Review" in title_text


def test_deck_without_title_slide():
    """Disabling include_title_slide omits the title slide cleanly."""
    sample = get_sample_deck()
    sample["conference"]["include_title_slide"] = False
    deck_request = DeckRequest.model_validate(sample)

    prs = Presentation(io.BytesIO(generate_deck(deck_request)))
    assert len(prs.slides) == 6
    assert "Case 1" in _slide_all_text(prs.slides[0])


# ---------------------------------------------------------------------------
# Case Summary filtering, optional sections, and Biomarker cards
# ---------------------------------------------------------------------------


def test_case_summary_populated_rows_only_and_empty_case():
    """Only populated pathology fields become table rows; an all-empty case does not crash."""
    two_field_case = CaseItem(
        id="c-2fields",
        case_label="Case Sparse",
        primary_diagnosis="Invasive ductal carcinoma, NST",
        ptnm_stage="pT1c pN0(sn)",
    )
    empty_case = CaseItem(
        id="c-empty",
        case_label="Case Empty",
    )
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False),
        cases=[two_field_case, empty_case],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))
    assert len(prs.slides) == 2

    # Slide 0: exactly 1 table with ONLY 2 rows
    tables_0 = [s.table for s in prs.slides[0].shapes if s.has_table]
    assert len(tables_0) == 1
    tbl = tables_0[0]
    assert len(tbl.rows) == 2
    assert tbl.cell(0, 0).text == "Primary Diagnosis"
    assert tbl.cell(0, 1).text == "Invasive ductal carcinoma, NST"
    assert tbl.cell(1, 0).text == "pTNM Stage"
    assert tbl.cell(1, 1).text == "pT1c pN0(sn)"

    # Slide 1: all-empty case renders placeholder cards without any 0-row table
    tables_1 = [s.table for s in prs.slides[1].shapes if s.has_table]
    assert len(tables_1) == 0
    empty_text = _slide_all_text(prs.slides[1])
    assert "No pathology summary fields entered." in empty_text
    assert "No biomarkers entered" in empty_text


def test_optional_sections_clinical_context_and_key_takeaway():
    """Clinical context and key takeaway render when populated and are omitted when blank."""
    with_sections = CaseItem(
        case_label="Case With Sections",
        primary_diagnosis="IDC",
        clinical_context="62F with palpable right breast lump.",
        key_takeaway="Discuss adjuvant endocrine therapy.",
    )
    without_sections = CaseItem(
        case_label="Case Without Sections",
        primary_diagnosis="ILC",
        clinical_context="   ",
        key_takeaway="",
    )
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False),
        cases=[with_sections, without_sections],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))

    text_with = _slide_all_text(prs.slides[0])
    assert "CLINICAL / IMAGING CONTEXT:" in text_with
    assert "62F with palpable right breast lump." in text_with
    assert "KEY TAKEAWAY / DISCUSSION:" in text_with
    assert "Discuss adjuvant endocrine therapy." in text_with

    text_without = _slide_all_text(prs.slides[1])
    assert "CLINICAL / IMAGING CONTEXT:" not in text_without
    assert "KEY TAKEAWAY / DISCUSSION:" not in text_without


def test_biomarker_profile_cards_rendering():
    """Populated biomarkers render as cards; unpopulated biomarkers are omitted."""
    case = CaseItem(
        case_label="Case Biomarkers",
        primary_diagnosis="Invasive lobular carcinoma",
        biomarkers=BiomarkerProfile(
            er="Positive (95%, strong)",
            pr="Positive (75%, moderate)",
            her2="Negative — IHC 1+ (HER2-low)",
            ki67="",
            additional_ihc="E-cadherin negative",
        ),
    )
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False),
        cases=[case],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))
    text = _slide_all_text(prs.slides[0])

    assert "BIOMARKER PROFILE" in text
    assert "ER" in text and "Positive (95%, strong)" in text
    assert "PR" in text and "Positive (75%, moderate)" in text
    assert "HER2 IHC / ISH" in text and "Negative — IHC 1+ (HER2-low)" in text
    assert "ADDITIONAL IHC" in text and "E-cadherin negative" in text
    assert "KI-67" not in text
    assert "No biomarkers entered" not in text


# ---------------------------------------------------------------------------
# Themes
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "theme_id",
    ["clinical_navy", "surgical_teal", "academic_burgundy", "neutral_slate"],
)
def test_all_four_themes_generate_valid_decks(theme_id: str):
    """All 4 clinical themes generate valid presentations without error."""
    assert theme_id in THEMES
    sample = get_sample_deck()
    sample["conference"]["theme"] = theme_id
    deck_request = DeckRequest.model_validate(sample)

    pptx_bytes = generate_deck(deck_request)
    prs = Presentation(io.BytesIO(pptx_bytes))
    assert len(prs.slides) == 7


# ---------------------------------------------------------------------------
# Image handling (TIFF, 16-bit TIFF, multi-page TIFF, RGBA PNG, JPEG, WEBP)
# ---------------------------------------------------------------------------


def test_tiff_and_standard_image_decoding():
    """decode_image_bytes handles 8-bit TIFF, 16-bit TIFF, multi-page TIFF, RGBA PNG, JPEG, WEBP."""
    # 1. Standard 8-bit RGB TIFF
    rgb_tif = _make_image_bytes("TIFF", (180, 120), "RGB", (200, 100, 150))
    img, fmt = decode_image_bytes(rgb_tif)
    assert fmt == "TIFF"
    assert img.mode == "RGB"
    assert img.size == (180, 120)

    # 2. 16-bit grayscale TIFF (full 16-bit range and 12-bit camera range)
    tif16 = _make_16bit_tiff_bytes((160, 120), max_val=60000)
    img16, fmt16 = decode_image_bytes(tif16)
    assert fmt16 == "TIFF"
    assert img16.mode == "RGB"
    assert img16.size == (160, 120)
    # Gradient should preserve dark left and bright right after 16->8 bit normalization
    assert img16.getpixel((0, 0))[0] < 10
    assert img16.getpixel((159, 0))[0] > 200

    tif12 = _make_16bit_tiff_bytes((100, 80), max_val=4000)
    img12, fmt12 = decode_image_bytes(tif12)
    assert fmt12 == "TIFF"
    assert img12.mode == "RGB"
    assert img12.getpixel((99, 0))[0] > 200

    # 3. Multi-page TIFF (2 frames -> frame 0 selected)
    mp_tif = _make_multipage_tiff_bytes((120, 90))
    img_mp, fmt_mp = decode_image_bytes(mp_tif)
    assert fmt_mp == "TIFF"
    assert img_mp.mode == "RGB"
    assert img_mp.size == (120, 90)
    # Frame 0 is red (220, 40, 40), frame 1 is blue
    r, g, b = img_mp.getpixel((10, 10))
    assert r > 200 and b < 60

    # 4. PNG with alpha (RGBA) -> composited onto white RGB
    rgba_png = _make_image_bytes("PNG", (100, 100), "RGBA", (0, 0, 255, 0))
    img_png, fmt_png = decode_image_bytes(rgba_png)
    assert fmt_png == "PNG"
    assert img_png.mode == "RGB"
    assert img_png.getpixel((50, 50)) == (255, 255, 255)

    # 5. JPEG
    jpeg_bytes = _make_image_bytes("JPEG", (140, 100), "RGB", (120, 160, 200))
    img_jpg, fmt_jpg = decode_image_bytes(jpeg_bytes)
    assert fmt_jpg == "JPEG"
    assert img_jpg.mode == "RGB"
    assert img_jpg.size == (140, 100)

    # 6. WEBP
    webp_bytes = _make_image_bytes("WEBP", (130, 95), "RGB", (90, 180, 110))
    img_webp, fmt_webp = decode_image_bytes(webp_bytes)
    assert fmt_webp == "WEBP"
    assert img_webp.mode == "RGB"
    assert img_webp.size == (130, 95)

    # Preview helper returns PNG data URL
    preview = image_to_preview_png(tif16)
    assert preview["width"] == 160
    assert preview["height"] == 120
    assert preview["format"] == "TIFF"
    assert preview["preview_data_url"].startswith("data:image/png;base64,")


def test_prepare_image_for_slot_contain_vs_cover():
    """Full Field ('contain') never crops and preserves exact 4:1 ratio; 'cover' fills slot."""
    panoramic_bytes = _make_image_bytes("PNG", (2000, 500), "RGB", (210, 170, 190))
    slot_w = 1_000_000
    slot_h = 1_000_000

    # Default / 'contain' (Full Field)
    buf_c, ox_c, oy_c, draw_w_c, draw_h_c = prepare_image_for_slot(
        panoramic_bytes, slot_w, slot_h, fit_mode="contain"
    )
    assert draw_w_c == slot_w
    assert draw_h_c < slot_h
    assert draw_h_c == slot_h // 4  # Exact 4:1 ratio preserved
    assert ox_c == 0
    assert oy_c == (slot_h - draw_h_c) // 2

    with Image.open(buf_c) as out_c:
        assert pytest.approx(out_c.width / out_c.height, rel=1e-3) == 4.0

    # 'cover' (Fill Frame)
    buf_f, ox_f, oy_f, draw_w_f, draw_h_f = prepare_image_for_slot(
        panoramic_bytes, slot_w, slot_h, fit_mode="cover"
    )
    assert draw_w_f == slot_w
    assert draw_h_f == slot_h
    assert ox_f == 0
    assert oy_f == 0

    with Image.open(buf_f) as out_f:
        # Center-cropped from 2000x500 to 500x500 (1:1 square matching slot)
        assert out_f.size == (500, 500)


# ---------------------------------------------------------------------------
# Photomicrograph layouts (1, 2, 3, 4) and >4-image spillover (5, 6)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("photo_count", [1, 2, 3, 4])
def test_photomicrograph_layouts_1_to_4_single_slide(photo_count: int):
    """1, 2, 3, and 4 images fit cleanly onto a single photomicrograph slide."""
    png_url = _bytes_to_data_url(_make_image_bytes("PNG", (320, 240), "RGB", (200, 140, 180)))
    photos = [
        PhotomicrographItem(
            id=f"p-{i}",
            filename=f"photo_{i}.png",
            image_data_url=png_url,
            stain="H&E",
            magnification=f"{10 * i}x",
            caption=f"Caption for photo {i}",
            fit_mode="contain",
        )
        for i in range(1, photo_count + 1)
    ]
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False),
        cases=[CaseItem(case_label=f"Case {photo_count}P", photos=photos)],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))

    # 1 summary slide + 1 photo slide
    assert len(prs.slides) == 2
    photo_slide = prs.slides[1]
    assert len(_slide_pictures(photo_slide)) == photo_count
    text = _slide_all_text(photo_slide)
    assert "Photomicrographs" in text
    assert "H&E • 10x" in text
    assert f"Caption for photo {photo_count}" in text


def test_photomicrograph_spillover_6_images():
    """6 images spill over into 2 slides (4 + 2) with headers referencing 1–4 and 5–6."""
    png_url = _bytes_to_data_url(_make_image_bytes("PNG", (240, 180), "RGB", (190, 150, 180)))
    photos = [
        PhotomicrographItem(
            id=f"p-{i}",
            filename=f"photo_{i}.png",
            image_data_url=png_url,
            stain="H&E",
            magnification="20x",
            caption=f"Field {i}",
        )
        for i in range(1, 7)
    ]
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False),
        cases=[CaseItem(case_label="Case 6P", photos=photos)],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))

    # 1 summary + 2 photo slides
    assert len(prs.slides) == 3
    assert len(_slide_pictures(prs.slides[1])) == 4
    assert len(_slide_pictures(prs.slides[2])) == 2

    slide1_text = _slide_all_text(prs.slides[1])
    slide2_text = _slide_all_text(prs.slides[2])
    assert "1–4" in slide1_text
    assert "5–6" in slide2_text


def test_photomicrograph_spillover_5_images():
    """5 images spill over into 2 slides with 4 + 1 pictures."""
    png_url = _bytes_to_data_url(_make_image_bytes("PNG", (240, 180), "RGB", (180, 160, 200)))
    photos = [
        PhotomicrographItem(
            id=f"p-{i}",
            filename=f"photo_{i}.png",
            image_data_url=png_url,
            stain="HER2 IHC",
            magnification="20x",
        )
        for i in range(1, 6)
    ]
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False),
        cases=[CaseItem(case_label="Case 5P", photos=photos)],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))

    assert len(prs.slides) == 3
    assert len(_slide_pictures(prs.slides[1])) == 4
    assert len(_slide_pictures(prs.slides[2])) == 1
    assert "1–4" in _slide_all_text(prs.slides[1])
    assert "5–5" in _slide_all_text(prs.slides[2])


# ---------------------------------------------------------------------------
# Custom hospital .pptx template injection
# ---------------------------------------------------------------------------


def test_custom_hospital_template_injection():
    """Template slide master, master shapes, and existing slides are preserved when appending."""
    template_bytes = _make_synthetic_hospital_template()
    req = DeckRequest(
        conference=ConferenceSettings(
            title="Weekly Breast Conference",
            include_title_slide=True,
        ),
        cases=[
            CaseItem(
                case_label="Case 1",
                primary_diagnosis="Invasive ductal carcinoma",
                ptnm_stage="pT1c pN0(sn)",
            )
        ],
    )

    out_bytes = generate_deck(req, template_bytes=template_bytes)
    prs = Presentation(io.BytesIO(out_bytes))

    # Slide master name and custom shape on master are preserved
    assert prs.slide_master.name == "Memorial Hospital Oncology Master"
    master_shape_names = [s.name for s in prs.slide_master.shapes]
    assert "HOSPITAL_MASTER_LOGO_SHAPE" in master_shape_names

    # 1 existing cover slide + 1 generated title slide + 1 case summary slide = 3 slides
    assert len(prs.slides) == 3
    assert "EXISTING HOSPITAL COVER SLIDE" in _slide_all_text(prs.slides[0])
    assert "Weekly Breast Conference" in _slide_all_text(prs.slides[1])
    assert "Case 1" in _slide_all_text(prs.slides[2])
    assert "Slide 3" in _slide_all_text(prs.slides[2])


# ---------------------------------------------------------------------------
# Phase 2: Photomicrograph Annotations
# ---------------------------------------------------------------------------


def test_render_annotations_on_image_arrow_circle_text_and_empty():
    """render_annotations_on_image draws arrow/circle/text cleanly and leaves empty lists unchanged."""
    blank = Image.new("RGB", (400, 300), (245, 240, 242))
    blank_bytes = blank.tobytes()

    # Empty annotations -> unchanged image
    unchanged = render_annotations_on_image(blank, [])
    assert unchanged.mode == "RGB"
    assert unchanged.size == blank.size
    assert unchanged.tobytes() == blank_bytes

    # Arrow + standard circle + degenerate point circle (x1==x2, y1==y2) + text label
    annotations = [
        AnnotationItem(
            id="ann-arrow",
            type="arrow",
            x1=0.15,
            y1=0.20,
            x2=0.45,
            y2=0.45,
            text="Invasive nest",
            color="#FACC15",
            stroke_width=3.0,
        ),
        AnnotationItem(
            id="ann-circle",
            type="circle",
            x1=0.55,
            y1=0.25,
            x2=0.80,
            y2=0.55,
            text="DCIS",
            color="#EF4444",
            stroke_width=3.0,
        ),
        AnnotationItem(
            id="ann-circle-fallback",
            type="circle",
            x1=0.30,
            y1=0.70,
            x2=0.30,
            y2=0.70,
            text="Mitosis",
            color="#22C55E",
            stroke_width=2.5,
        ),
        AnnotationItem(
            id="ann-text",
            type="text",
            x1=0.60,
            y1=0.80,
            x2=0.60,
            y2=0.80,
            text="Margin <1 mm",
            color="#38BDF8",
            stroke_width=2.0,
        ),
    ]

    annotated = render_annotations_on_image(blank, annotations)
    assert annotated.mode == "RGB"
    assert annotated.size == blank.size
    assert annotated.tobytes() != blank_bytes

    # Verify individual degenerate circle fallback alone visibly modifies pixels
    point_circle_only = render_annotations_on_image(
        blank,
        [AnnotationItem(type="circle", x1=0.5, y1=0.5, x2=0.5, y2=0.5, color="#EF4444")],
    )
    assert point_circle_only.mode == "RGB"
    assert point_circle_only.size == blank.size
    assert point_circle_only.tobytes() != blank_bytes


@pytest.mark.parametrize("fit_mode", ["contain", "cover"])
def test_generate_deck_with_annotated_photomicrographs(fit_mode: str):
    """generate_deck bakes annotations cleanly for both 'contain' and 'cover' fit modes."""
    png_url = _bytes_to_data_url(_make_image_bytes("PNG", (400, 300), "RGB", (235, 220, 230)))
    photo = PhotomicrographItem(
        id="p-anno",
        filename="annotated_he.png",
        image_data_url=png_url,
        stain="H&E",
        magnification="20x",
        caption="Annotated invasive focus",
        fit_mode=fit_mode,
        annotations=[
            AnnotationItem(
                id="a1",
                type="arrow",
                x1=0.2,
                y1=0.2,
                x2=0.5,
                y2=0.5,
                text="LVI",
                color="#FACC15",
                stroke_width=3.0,
            ),
            AnnotationItem(
                id="a2",
                type="circle",
                x1=0.6,
                y1=0.6,
                x2=0.6,
                y2=0.6,
                color="#EF4444",
            ),
            AnnotationItem(
                id="a3",
                type="text",
                x1=0.1,
                y1=0.85,
                x2=0.1,
                y2=0.85,
                text="Grade 3",
                color="#FFFFFF",
            ),
        ],
    )
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False),
        cases=[
            CaseItem(
                case_label="Case Annotated",
                primary_diagnosis="Invasive ductal carcinoma, NST",
                photos=[photo],
            )
        ],
    )

    pptx_bytes = generate_deck(req)
    prs = Presentation(io.BytesIO(pptx_bytes))
    assert len(prs.slides) == 2
    assert len(_slide_pictures(prs.slides[1])) == 1
    assert "Annotated invasive focus" in _slide_all_text(prs.slides[1])


# ---------------------------------------------------------------------------
# Phase 2: Flexible Layout Modes (combined vs two_slide)
# ---------------------------------------------------------------------------


def _make_photos(count: int) -> List[PhotomicrographItem]:
    png_url = _bytes_to_data_url(_make_image_bytes("PNG", (320, 240), "RGB", (200, 150, 185)))
    return [
        PhotomicrographItem(
            id=f"p-{i}",
            filename=f"slide_{i}.png",
            image_data_url=png_url,
            stain="H&E",
            magnification=f"{10 * i}x",
            caption=f"Field {i}",
        )
        for i in range(1, count + 1)
    ]


def test_combined_layout_zero_photos():
    """layout_mode='combined' with 0 photos produces 1 standard summary slide (no title slide)."""
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False, layout_mode="combined"),
        cases=[
            CaseItem(
                case_label="Case 0P",
                primary_diagnosis="Invasive ductal carcinoma",
                ptnm_stage="pT1c pN0(sn)",
                photos=[],
            )
        ],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))
    assert len(prs.slides) == 1
    assert any(s.has_table for s in prs.slides[0].shapes)
    assert len(_slide_pictures(prs.slides[0])) == 0


def test_combined_layout_one_photo():
    """layout_mode='combined' with 1 photo produces 1 slide with BOTH pathology table and 1 picture."""
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False, layout_mode="combined"),
        cases=[
            CaseItem(
                case_label="Case 1P",
                primary_diagnosis="Invasive ductal carcinoma",
                nottingham_grade="Grade 2",
                photos=_make_photos(1),
            )
        ],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))
    assert len(prs.slides) == 1
    slide = prs.slides[0]
    assert any(s.has_table for s in slide.shapes)
    assert len(_slide_pictures(slide)) == 1


def test_combined_layout_two_photos():
    """layout_mode='combined' with 2 photos produces 1 slide with BOTH pathology table and 2 pictures."""
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False, layout_mode="combined"),
        cases=[
            CaseItem(
                case_label="Case 2P",
                primary_diagnosis="Invasive lobular carcinoma",
                nottingham_grade="Grade 2",
                photos=_make_photos(2),
            )
        ],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))
    assert len(prs.slides) == 1
    slide = prs.slides[0]
    assert any(s.has_table for s in slide.shapes)
    assert len(_slide_pictures(slide)) == 2


def test_combined_layout_four_photos_spillover():
    """layout_mode='combined' with 4 photos -> 1 combined slide (table + 2 pics) + 1 spillover slide (2 pics, 3–4 of 4)."""
    req = DeckRequest(
        conference=ConferenceSettings(include_title_slide=False, layout_mode="combined"),
        cases=[
            CaseItem(
                case_label="Case 4P",
                primary_diagnosis="Invasive ductal carcinoma",
                ptnm_stage="pT2 pN1a",
                photos=_make_photos(4),
            )
        ],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))
    assert len(prs.slides) == 2

    slide0 = prs.slides[0]
    assert any(s.has_table for s in slide0.shapes)
    assert len(_slide_pictures(slide0)) == 2

    slide1 = prs.slides[1]
    assert not any(s.has_table for s in slide1.shapes)
    assert len(_slide_pictures(slide1)) == 2
    spillover_text = _slide_all_text(slide1)
    assert ("3–4 of 4" in spillover_text) or ("3-4" in spillover_text)


# ---------------------------------------------------------------------------
# Phase 2: Customizable Hospital Header & Footer Slots
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("layout_mode", ["two_slide", "combined"])
def test_custom_header_and_footer_slots_both_layouts(layout_mode: str):
    """Custom header_text and footer_text appear on generated slides in both two_slide and combined modes."""
    header_str = "CONFIDENTIAL — BREAST TUMOR BOARD"
    footer_str = "Dept of Pathology • Conference Use Only"

    req = DeckRequest(
        conference=ConferenceSettings(
            include_title_slide=False,
            layout_mode=layout_mode,
            header_text=header_str,
            footer_text=footer_str,
        ),
        cases=[
            CaseItem(
                case_label="Case HF",
                specimen="Right breast lumpectomy",
                primary_diagnosis="Invasive ductal carcinoma, NST",
                photos=_make_photos(2),
            )
        ],
    )
    prs = Presentation(io.BytesIO(generate_deck(req)))
    expected_slides = 2 if layout_mode == "two_slide" else 1
    assert len(prs.slides) == expected_slides

    for slide in prs.slides:
        text_frame_content = "\n".join(
            s.text_frame.text for s in slide.shapes if s.has_text_frame
        )
        assert header_str in text_frame_content
        assert footer_str in text_frame_content

