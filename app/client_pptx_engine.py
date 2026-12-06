"""Exact client-format 16:9 PowerPoint (.pptx) generator for TumorBoard Mate.

Produces slides matching the hospital tumor board deck layout:
- 16:9 widescreen (13.333" x 7.5")
- Clinical navy (#004278) header accents, horizontal dividers, and footer bar
- Optional hospital logos extracted cleanly from an uploaded template or bundled deck
- Indented Arial pathology bullet outlines with automatic font scaling (never clips)
- Clean blank or 1-4 photomicrograph slides with baked annotations and stain/mag pills
- Centered Thank You closing slide
"""

from __future__ import annotations

import io
from pathlib import Path
from typing import Tuple

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from app.image_utils import decode_data_url, prepare_image_for_slot
from app.models import FreeTextDeckRequest, PhotomicrographItem, SlideBullet, SlidePage
from app.text_parser import _estimate_bullet_visual_lines, build_deck_slides

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)

NAVY_RGB = RGBColor(0x00, 0x42, 0x78)
DARK_TEXT_RGB = RGBColor(0x11, 0x18, 0x27)
MUTED_TEXT_RGB = RGBColor(0x33, 0x41, 0x55)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
BORDER_LIGHT_RGB = RGBColor(0xCB, 0xD5, 0xE1)
CARD_BG_RGB = RGBColor(0xF8, 0xFA, 0xFC)

BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_CLIENT_TEMPLATE_PATH = (
    BASE_DIR / "resources" / "Tumor Board  110526_JC - Copy (1).pptx"
)


# ---------------------------------------------------------------------------
# Logo extraction from template bytes or default client deck
# ---------------------------------------------------------------------------


def _extract_logos_from_pptx_bytes(data: bytes) -> Tuple[bytes | None, bytes | None]:
    """Extract (title_logo_bytes, footer_logo_bytes) safely from a reference .pptx."""
    title_logo: bytes | None = None
    footer_logo: bytes | None = None

    try:
        prs = Presentation(io.BytesIO(data))
    except Exception:
        return None, None

    for idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if shape.shape_type != 13:  # PICTURE
                continue
            try:
                blob = shape.image.blob
            except Exception:
                continue
            top_in = shape.top / 914400.0
            if idx == 0 and title_logo is None:
                title_logo = blob
            elif top_in >= 5.5 and footer_logo is None:
                footer_logo = blob
        if title_logo and footer_logo:
            break

    return title_logo, footer_logo


def _resolve_logos(
    use_client_template: bool,
    template_bytes: bytes | None,
) -> Tuple[bytes | None, bytes | None]:
    """Resolve (title_logo, footer_logo) from uploaded template or bundled client deck."""
    if template_bytes:
        t_logo, f_logo = _extract_logos_from_pptx_bytes(template_bytes)
        if t_logo or f_logo:
            return t_logo, f_logo

    if use_client_template and DEFAULT_CLIENT_TEMPLATE_PATH.is_file():
        try:
            raw = DEFAULT_CLIENT_TEMPLATE_PATH.read_bytes()
            return _extract_logos_from_pptx_bytes(raw)
        except Exception:
            return None, None

    return None, None


# ---------------------------------------------------------------------------
# Shared slide chrome helpers
# ---------------------------------------------------------------------------


def _get_blank_layout(prs: Presentation):
    for layout in prs.slide_layouts:
        if (layout.name or "").strip().lower() == "blank":
            return layout
    if len(prs.slide_layouts) > 6:
        return prs.slide_layouts[6]
    return prs.slide_layouts[-1]


def _set_paragraph_bullet(paragraph, bullet_char: str | None, indent_in: float, hanging_in: float = 0.22) -> None:
    """Apply clean PowerPoint XML indentation and bullet glyph (or explicit buNone)."""
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buFont"):
        existing = pPr.find(qn(tag))
        if existing is not None:
            pPr.remove(existing)

    if bullet_char:
        pPr.set("marL", str(int(Inches(indent_in))))
        pPr.set("indent", str(-int(Inches(hanging_in))))
        buFont = etree.SubElement(pPr, qn("a:buFont"))
        buFont.set("typeface", "Arial")
        buChar = etree.SubElement(pPr, qn("a:buChar"))
        buChar.set("char", bullet_char)
    else:
        pPr.set("marL", str(int(Inches(indent_in))))
        pPr.set("indent", "0")
        etree.SubElement(pPr, qn("a:buNone"))


def _add_horizontal_line(slide, x_in: float, y_in: float, width_in: float, pt_width: float = 1.5) -> None:
    connector = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(x_in),
        Inches(y_in),
        Inches(x_in + width_in),
        Inches(y_in),
    )
    connector.line.color.rgb = NAVY_RGB
    connector.line.width = Pt(pt_width)


def _add_footer_bar(slide, slide_number: int, footer_logo: bytes | None) -> None:
    """Render the exact client bottom navy bar, white slide number, and hospital logo."""
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.0),
        Inches(6.92),
        SLIDE_WIDTH,
        Inches(0.58),
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY_RGB
    bar.line.fill.background()

    num_box = slide.shapes.add_textbox(Inches(0.67), Inches(6.95), Inches(2.0), Inches(0.40))
    tf = num_box.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = str(slide_number)
    run.font.name = "Arial"
    run.font.size = Pt(14)
    run.font.color.rgb = WHITE_RGB

    if footer_logo:
        try:
            slide.shapes.add_picture(
                io.BytesIO(footer_logo),
                Inches(11.32),
                Inches(6.96),
                width=Inches(1.70),
                height=Inches(0.48),
            )
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Slide renderers
# ---------------------------------------------------------------------------


def _render_title_slide(
    prs: Presentation,
    request: FreeTextDeckRequest,
    title_logo: bytes | None,
) -> None:
    slide = prs.slides.add_slide(_get_blank_layout(prs))
    conf = request.conference

    if title_logo:
        try:
            slide.shapes.add_picture(
                io.BytesIO(title_logo),
                Inches(8.43),
                Inches(0.78),
                width=Inches(3.71),
                height=Inches(1.05),
            )
        except Exception:
            pass

    _add_horizontal_line(slide, x_in=1.43, y_in=2.44, width_in=11.90, pt_width=2.0)

    title_box = slide.shapes.add_textbox(Inches(0.74), Inches(2.89), Inches(12.08), Inches(2.22))
    tf = title_box.text_frame
    tf.word_wrap = True
    p_title = tf.paragraphs[0]
    p_title.alignment = PP_ALIGN.LEFT
    r_title = p_title.add_run()
    r_title.text = (conf.title or "MULTIDISCIPLINARY BREAST CONFERENCE").strip()
    r_title.font.name = "Helvetica"
    r_title.font.size = Pt(40)
    r_title.font.bold = True
    r_title.font.color.rgb = NAVY_RGB

    if conf.subtitle and conf.subtitle.strip():
        p_sub = tf.add_paragraph()
        p_sub.alignment = PP_ALIGN.LEFT
        p_sub.space_before = Pt(8)
        r_sub = p_sub.add_run()
        r_sub.text = conf.subtitle.strip()
        r_sub.font.name = "Helvetica"
        r_sub.font.size = Pt(44)
        r_sub.font.color.rgb = NAVY_RGB

    presenter_lines = [
        line.strip()
        for line in (conf.fellow, conf.attending)
        if line and line.strip()
    ]
    if presenter_lines or (conf.date and conf.date.strip()):
        pres_box = slide.shapes.add_textbox(Inches(1.43), Inches(5.39), Inches(10.71), Inches(1.55))
        ptf = pres_box.text_frame
        ptf.word_wrap = True
        first = True
        for line in presenter_lines:
            p = ptf.paragraphs[0] if first else ptf.add_paragraph()
            first = False
            p.space_after = Pt(6)
            r = p.add_run()
            r.text = line
            r.font.name = "Arial"
            r.font.size = Pt(24)
            r.font.color.rgb = DARK_TEXT_RGB
        if conf.date and conf.date.strip():
            p = ptf.paragraphs[0] if first else ptf.add_paragraph()
            p.space_before = Pt(4)
            r = p.add_run()
            r.text = conf.date.strip()
            r.font.name = "Arial"
            r.font.size = Pt(18)
            r.font.color.rgb = MUTED_TEXT_RGB


def _choose_body_font_size(bullets: list[SlideBullet]) -> float:
    """Auto-scale body font size cleanly so text never clips into the bottom footer bar."""
    if not bullets:
        return 18.0
    est_lines = sum(_estimate_bullet_visual_lines(b) for b in bullets)
    if est_lines <= 7.0:
        return 18.0
    if est_lines <= 13.5:
        return 15.0
    if est_lines <= 18.5:
        return 13.5
    return 12.0


def _render_case_summary_slide(
    prs: Presentation,
    slide_page: SlidePage,
    footer_logo: bytes | None,
) -> None:
    slide = prs.slides.add_slide(_get_blank_layout(prs))

    # Top-left navy accent rectangle + horizontal divider line
    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.68),
        Inches(0.67),
        Inches(0.23),
        Inches(0.38),
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = NAVY_RGB
    accent.line.fill.background()

    _add_horizontal_line(slide, x_in=0.68, y_in=1.06, width_in=12.18, pt_width=1.5)

    # Case header
    hdr_box = slide.shapes.add_textbox(Inches(1.14), Inches(0.38), Inches(10.53), Inches(0.58))
    htf = hdr_box.text_frame
    htf.word_wrap = True
    hp = htf.paragraphs[0]
    hrun = hp.add_run()
    hrun.text = slide_page.header
    hrun.font.name = "Helvetica"
    hrun.font.size = Pt(28)
    hrun.font.bold = True
    hrun.font.color.rgb = NAVY_RGB

    # Indented Arial bullet outline
    body_box = slide.shapes.add_textbox(Inches(0.66), Inches(1.25), Inches(12.0), Inches(5.45))
    btf = body_box.text_frame
    btf.word_wrap = True
    btf.margin_left = Inches(0.05)
    btf.margin_right = Inches(0.05)
    btf.margin_top = Inches(0.04)
    btf.margin_bottom = Inches(0.04)

    font_pt = _choose_body_font_size(slide_page.bullets)
    space_after_pt = 4.0 if font_pt >= 15.0 else 2.5

    for idx, b in enumerate(slide_page.bullets):
        p = btf.paragraphs[0] if idx == 0 else btf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT

        if b.is_date and idx > 0:
            p.space_before = Pt(8 if font_pt >= 15.0 else 5)
        elif b.level == 0 and b.bold and idx > 0:
            prev = slide_page.bullets[idx - 1]
            p.space_before = Pt(1.5 if prev.is_date else (5 if font_pt >= 15.0 else 3))
        else:
            p.space_before = Pt(0)

        p.space_after = Pt(space_after_pt)

        if b.level <= 0:
            _set_paragraph_bullet(p, bullet_char=None, indent_in=0.0)
        elif b.level == 1:
            _set_paragraph_bullet(p, bullet_char="•", indent_in=0.35, hanging_in=0.22)
        else:
            _set_paragraph_bullet(p, bullet_char="◦", indent_in=0.70, hanging_in=0.22)

        run = p.add_run()
        run.text = b.text
        run.font.name = "Arial"
        run.font.size = Pt(font_pt)
        run.font.bold = bool(b.bold or b.is_date)
        run.font.color.rgb = NAVY_RGB if b.is_date else DARK_TEXT_RGB

    _add_footer_bar(slide, slide_page.slide_number, footer_logo)


def _photo_slot_rects(count: int) -> list[Tuple[float, float, float, float]]:
    """Compute (left, top, width, height) in inches for 1..4 photomicrographs."""
    left_m = 0.45
    top_m = 0.78
    avail_w = 12.43
    avail_h = 5.95
    gap = 0.22

    if count == 1:
        return [(left_m, top_m, avail_w, avail_h)]
    if count == 2:
        w = (avail_w - gap) / 2.0
        return [
            (left_m, top_m, w, avail_h),
            (left_m + w + gap, top_m, w, avail_h),
        ]
    if count == 3:
        w = (avail_w - 2 * gap) / 3.0
        return [
            (left_m, top_m, w, avail_h),
            (left_m + w + gap, top_m, w, avail_h),
            (left_m + 2 * (w + gap), top_m, w, avail_h),
        ]
    # 4 photos: 2x2 grid
    w = (avail_w - gap) / 2.0
    h = (avail_h - gap) / 2.0
    return [
        (left_m, top_m, w, h),
        (left_m + w + gap, top_m, w, h),
        (left_m, top_m + h + gap, w, h),
        (left_m + w + gap, top_m + h + gap, w, h),
    ]


def _render_photo_card(
    slide,
    photo: PhotomicrographItem,
    rect_in: Tuple[float, float, float, float],
) -> None:
    x, y, w, h = rect_in

    # Subtle light frame behind image
    frame = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(x),
        Inches(y),
        Inches(w),
        Inches(h),
    )
    frame.fill.solid()
    frame.fill.fore_color.rgb = CARD_BG_RGB
    frame.line.color.rgb = BORDER_LIGHT_RGB
    frame.line.width = Pt(0.75)

    has_caption = bool(photo.caption and photo.caption.strip())
    caption_h = 0.36 if has_caption else 0.0
    pad = 0.06
    img_x = x + pad
    img_y = y + pad
    img_w = max(0.2, w - 2 * pad)
    img_h = max(0.2, h - 2 * pad - caption_h)

    if photo.image_data_url:
        try:
            raw_bytes = decode_data_url(photo.image_data_url)
            buf, off_x, off_y, draw_w, draw_h = prepare_image_for_slot(
                raw_bytes,
                slot_w_emu=int(Inches(img_w)),
                slot_h_emu=int(Inches(img_h)),
                fit_mode=photo.fit_mode,
                annotations=photo.annotations,
            )
            slide.shapes.add_picture(
                buf,
                int(Inches(img_x)) + off_x,
                int(Inches(img_y)) + off_y,
                width=draw_w,
                height=draw_h,
            )
        except Exception:
            pass

    # Stain • Magnification pill in top-left corner of the photo card
    pill_parts = [p.strip() for p in (photo.stain, photo.magnification) if p and p.strip()]
    if pill_parts:
        pill_text = " • ".join(pill_parts)
        pill_w = min(w - 0.2, max(1.1, len(pill_text) * 0.095 + 0.32))
        pill = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x + 0.12),
            Inches(y + 0.12),
            Inches(pill_w),
            Inches(0.30),
        )
        pill.fill.solid()
        pill.fill.fore_color.rgb = NAVY_RGB
        pill.line.fill.background()
        ptf = pill.text_frame
        ptf.word_wrap = False
        ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
        pp = ptf.paragraphs[0]
        pp.alignment = PP_ALIGN.CENTER
        pr = pp.add_run()
        pr.text = pill_text
        pr.font.name = "Arial"
        pr.font.size = Pt(10.5)
        pr.font.bold = True
        pr.font.color.rgb = WHITE_RGB

    # Optional caption bar at bottom of card
    if has_caption:
        cap_box = slide.shapes.add_textbox(
            Inches(x + 0.08),
            Inches(y + h - caption_h),
            Inches(w - 0.16),
            Inches(caption_h),
        )
        ctf = cap_box.text_frame
        ctf.word_wrap = True
        ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
        cp = ctf.paragraphs[0]
        cp.alignment = PP_ALIGN.LEFT
        cr = cp.add_run()
        cr.text = photo.caption.strip()
        cr.font.name = "Arial"
        cr.font.size = Pt(10.5)
        cr.font.color.rgb = MUTED_TEXT_RGB


def _render_case_photos_slide(
    prs: Presentation,
    slide_page: SlidePage,
    footer_logo: bytes | None,
) -> None:
    slide = prs.slides.add_slide(_get_blank_layout(prs))

    # Top-left header matching client photo slides
    hdr_box = slide.shapes.add_textbox(Inches(0.20), Inches(0.08), Inches(10.53), Inches(0.58))
    htf = hdr_box.text_frame
    htf.word_wrap = True
    hp = htf.paragraphs[0]
    hrun = hp.add_run()
    hrun.text = slide_page.header
    hrun.font.name = "Helvetica"
    hrun.font.size = Pt(28)
    hrun.font.bold = True
    hrun.font.color.rgb = NAVY_RGB

    photos = slide_page.photos[:4]
    if photos:
        rects = _photo_slot_rects(len(photos))
        for photo, rect in zip(photos, rects):
            _render_photo_card(slide, photo, rect)

    _add_footer_bar(slide, slide_page.slide_number, footer_logo)


def _render_thank_you_slide(
    prs: Presentation,
    slide_page: SlidePage,
    footer_logo: bytes | None,
) -> None:
    slide = prs.slides.add_slide(_get_blank_layout(prs))

    box = slide.shapes.add_textbox(Inches(0.67), Inches(2.65), Inches(12.0), Inches(1.80))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = slide_page.header or "Thank you"
    run.font.name = "Helvetica"
    run.font.size = Pt(44)
    run.font.bold = True
    run.font.color.rgb = NAVY_RGB

    _add_footer_bar(slide, slide_page.slide_number, footer_logo)


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------


def generate_client_deck(
    request: FreeTextDeckRequest,
    template_bytes: bytes | None = None,
) -> bytes:
    """Generate a 16:9 client-format PowerPoint deck entirely in memory."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    title_logo, footer_logo = _resolve_logos(
        use_client_template=request.conference.use_client_template,
        template_bytes=template_bytes,
    )

    slides = build_deck_slides(request)

    for slide_page in slides:
        if slide_page.kind == "title":
            _render_title_slide(prs, request, title_logo)
        elif slide_page.kind == "case_summary":
            _render_case_summary_slide(prs, slide_page, footer_logo)
        elif slide_page.kind == "case_photos":
            _render_case_photos_slide(prs, slide_page, footer_logo)
        elif slide_page.kind == "thank_you":
            _render_thank_you_slide(prs, slide_page, footer_logo)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()
