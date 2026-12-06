"""Unit tests for the exact client-format 16:9 PowerPoint (.pptx) generator."""

from __future__ import annotations

import base64
import io

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

from app.client_pptx_engine import DEFAULT_CLIENT_TEMPLATE_PATH, generate_client_deck
from app.client_sample_data import get_client_sample_deck
from app.models import (
    AnnotationItem,
    FreeTextCaseItem,
    FreeTextDeckRequest,
    PhotomicrographItem,
    TextBlockItem,
    TumorBoardConference,
)
from app.text_parser import parse_deck_to_slides


def _make_png_bytes(color: tuple[int, int, int] = (180, 120, 160), size: tuple[int, int] = (240, 180)) -> bytes:
    img = Image.new("RGB", size, color)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _make_png_data_url(color: tuple[int, int, int] = (180, 120, 160), size: tuple[int, int] = (240, 180)) -> str:
    b64 = base64.b64encode(_make_png_bytes(color=color, size=size)).decode("ascii")
    return f"data:image/png;base64,{b64}"


def _slide_text(slide) -> str:
    return "\n".join(shape.text_frame.text for shape in slide.shapes if shape.has_text_frame)


def _picture_count(slide) -> int:
    return sum(1 for shape in slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE)


def _make_custom_logo_template_bytes() -> bytes:
    """Create a minimal .pptx template with a title logo on slide 0 and a footer logo on slide 1."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    s0 = prs.slides.add_slide(blank)
    s0.shapes.add_picture(
        io.BytesIO(_make_png_bytes((0, 66, 120), (200, 60))),
        Inches(8.5),
        Inches(0.8),
        width=Inches(3.0),
        height=Inches(0.9),
    )

    s1 = prs.slides.add_slide(blank)
    s1.shapes.add_picture(
        io.BytesIO(_make_png_bytes((15, 118, 110), (160, 48))),
        Inches(11.0),
        Inches(6.8),
        width=Inches(1.6),
        height=Inches(0.48),
    )

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def test_generate_client_deck_sample_with_client_template():
    """generate_client_deck() with use_client_template=True builds valid 16:9 deck with logos and structure."""
    req = FreeTextDeckRequest.model_validate(get_client_sample_deck())
    req.conference.use_client_template = True

    parsed = parse_deck_to_slides(req)
    pptx_bytes = generate_client_deck(req)

    prs = Presentation(io.BytesIO(pptx_bytes))
    assert prs.slide_width == Inches(13.333)
    assert prs.slide_height == Inches(7.5)
    assert len(prs.slides) == parsed["summary"]["total_slides"]

    # Slide 0: Title slide
    title_text = _slide_text(prs.slides[0])
    assert "MULTIDISCIPLINARY BREAST CONFERENCE" in title_text
    assert "PATHOLOGY" in title_text

    # Last slide: Thank you
    last_text = _slide_text(prs.slides[-1])
    assert "Thank you" in last_text

    # Verify Case 1, Case 5, and High-Risk Case 1 summary & photo slides
    slide_texts = [_slide_text(s) for s in prs.slides]
    case1_slides = [t for t in slide_texts if "CASE 1 – ES" in t]
    case5_slides = [t for t in slide_texts if "CASE 5 – EAK" in t]
    hr1_slides = [t for t in slide_texts if "HIGH RISK CASE 1 – MGH" in t]

    # Case 1 has summary + blank photo placeholder slide
    assert len(case1_slides) >= 2
    # Case 5 has multiple paginated summary slides + blank photo placeholder slide
    assert len(case5_slides) >= 3
    # High-Risk Case 1 has include_photo_slide=False -> exactly 1 summary slide, no photo slide
    assert len(hr1_slides) == 1

    # Verify bundled client template logos were extracted cleanly
    if DEFAULT_CLIENT_TEMPLATE_PATH.is_file():
        assert _picture_count(prs.slides[0]) == 1, "Title slide should include extracted title logo"
        for idx in range(1, len(prs.slides)):
            assert _picture_count(prs.slides[idx]) == 1, (
                f"Slide {idx + 1} should include extracted footer logo"
            )


def test_generate_client_deck_without_client_template_has_zero_logos():
    """generate_client_deck() with use_client_template=False embeds 0 logos and remains valid 16:9."""
    req = FreeTextDeckRequest.model_validate(get_client_sample_deck())
    req.conference.use_client_template = False

    pptx_bytes = generate_client_deck(req)
    prs = Presentation(io.BytesIO(pptx_bytes))

    assert prs.slide_width == Inches(13.333)
    assert prs.slide_height == Inches(7.5)
    assert len(prs.slides) > 0
    for idx, slide in enumerate(prs.slides):
        assert _picture_count(slide) == 0, f"Expected 0 pictures on slide {idx + 1} without template"


def test_generate_client_deck_five_annotated_photomicrographs_spillover():
    """A case with 5 photomicrographs + annotations produces 2 photo slides (4 + 1 spillover)."""
    photos = [
        PhotomicrographItem(
            id=f"ph-{i}",
            filename=f"micro_{i}.png",
            image_data_url=_make_png_data_url(color=(150 + i * 15, 100 + i * 10, 170)),
            stain="H&E" if i % 2 else "ER",
            magnification=f"{i * 4}x",
            caption=f"Field {i}: invasive focus",
            fit_mode="contain" if i % 2 else "cover",
            annotations=[
                AnnotationItem(
                    id=f"a-{i}-1",
                    type="arrow",
                    x1=0.15,
                    y1=0.20,
                    x2=0.55,
                    y2=0.50,
                    text="LVI",
                    color="#FACC15",
                    stroke_width=3.0,
                ),
                AnnotationItem(
                    id=f"a-{i}-2",
                    type="circle",
                    x1=0.60,
                    y1=0.60,
                    x2=0.85,
                    y2=0.85,
                    text="DCIS",
                    color="#EF4444",
                    stroke_width=2.5,
                ),
                AnnotationItem(
                    id=f"a-{i}-3",
                    type="text",
                    x1=0.10,
                    y1=0.88,
                    x2=0.10,
                    y2=0.88,
                    text=f"Note {i}",
                    color="#38BDF8",
                    stroke_width=2.0,
                ),
            ],
        )
        for i in range(1, 6)
    ]

    req = FreeTextDeckRequest(
        conference=TumorBoardConference(
            use_client_template=False,
            include_title_slide=False,
            include_thank_you_slide=False,
        ),
        cases=[
            FreeTextCaseItem(
                id="photo-case-1",
                category="cancer",
                case_number=3,
                initials="PH",
                include_photo_slide=True,
                text_blocks=[
                    TextBlockItem(
                        id="b1",
                        date="10/28/26",
                        content="A. Left breast biopsy:\n- Invasive ductal carcinoma, Nottingham grade 2.\n",
                    )
                ],
                photos=photos,
            )
        ],
    )

    pptx_bytes = generate_client_deck(req)
    prs = Presentation(io.BytesIO(pptx_bytes))

    # 1 summary slide + 2 photo slides (4 + 1) = 3 slides
    assert len(prs.slides) == 3
    assert _picture_count(prs.slides[0]) == 0
    assert _picture_count(prs.slides[1]) == 4
    assert _picture_count(prs.slides[2]) == 1

    slide1_text = _slide_text(prs.slides[1])
    slide2_text = _slide_text(prs.slides[2])
    assert "CASE 3 – PH" in slide1_text
    assert "Field 1: invasive focus" in slide1_text
    assert "Field 4: invasive focus" in slide1_text
    assert "CASE 3 – PH" in slide2_text
    assert "Field 5: invasive focus" in slide2_text


def test_generate_client_deck_custom_template_and_corrupt_template_fallback():
    """Custom uploaded .pptx template extracts logos; corrupt template bytes fall back gracefully."""
    req = FreeTextDeckRequest(
        conference=TumorBoardConference(
            use_client_template=False,
            include_title_slide=True,
            include_thank_you_slide=True,
        ),
        cases=[
            FreeTextCaseItem(
                id="tmpl-case-1",
                category="cancer",
                case_number=1,
                initials="TM",
                include_photo_slide=False,
                text_blocks=[
                    TextBlockItem(
                        id="t1",
                        date="11/02/26",
                        content="A. Right breast core biopsy:\n- Invasive ductal carcinoma, grade 1.\n",
                    )
                ],
            )
        ],
    )

    # Custom template with title & footer logos
    custom_bytes = _make_custom_logo_template_bytes()
    out_custom = generate_client_deck(req, template_bytes=custom_bytes)
    prs_custom = Presentation(io.BytesIO(out_custom))
    assert prs_custom.slide_width == Inches(13.333)
    assert prs_custom.slide_height == Inches(7.5)
    assert len(prs_custom.slides) == 3  # Title + Case 1 + Thank you
    assert _picture_count(prs_custom.slides[0]) == 1  # Custom title logo
    assert _picture_count(prs_custom.slides[1]) == 1  # Custom footer logo
    assert _picture_count(prs_custom.slides[2]) == 1  # Custom footer logo

    # Corrupt template bytes -> graceful fallback, no crash
    out_corrupt = generate_client_deck(req, template_bytes=b"corrupt-not-a-pptx-archive")
    prs_corrupt = Presentation(io.BytesIO(out_corrupt))
    assert prs_corrupt.slide_width == Inches(13.333)
    assert prs_corrupt.slide_height == Inches(7.5)
    assert len(prs_corrupt.slides) == 3
    assert all(_picture_count(s) == 0 for s in prs_corrupt.slides)
