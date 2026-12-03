"""Publication-grade 16:9 PowerPoint (.pptx) generator for breast pathology tumor boards.

Zero clinical computation is performed: all text and images are formatted and
laid out exactly as entered by the pathologist. Supports hospital .pptx template
preservation by appending slides onto the template's blank layout without
modifying its slide master or covering master backgrounds.
"""

from __future__ import annotations

import io
import math
from typing import List, Sequence, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Inches, Pt

from app.image_utils import decode_data_url, prepare_image_for_slot
from app.models import CaseItem, ConferenceSettings, DeckRequest, PhotomicrographItem
from app.themes import ClinicalTheme, get_theme

FONT_FAMILY = "Calibri"
DEFAULT_SLIDE_WIDTH = Inches(13.333)
DEFAULT_SLIDE_HEIGHT = Inches(7.5)
PHOTOS_PER_SLIDE = 4

WHITE_RGB = RGBColor(255, 255, 255)
LIGHT_TEXT_RGB = RGBColor(226, 232, 240)


def _rgb(tup: Tuple[int, int, int]) -> RGBColor:
    return RGBColor(tup[0], tup[1], tup[2])


def _find_blank_layout(prs: Presentation):
    """Find a blank slide layout without disturbing the template's slide master."""
    for layout in prs.slide_layouts:
        if (layout.name or "").strip().lower() == "blank":
            return layout
    if len(prs.slide_layouts) > 6 and len(prs.slide_layouts[6].placeholders) == 0:
        return prs.slide_layouts[6]
    try:
        return min(prs.slide_layouts, key=lambda lay: len(lay.placeholders))
    except ValueError:
        return prs.slide_layouts[-1]


def _set_slide_bg(slide, color: RGBColor) -> None:
    """Apply a solid background color to a slide (used only when no template is provided)."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _set_no_line(shape) -> None:
    shape.line.fill.background()


def _set_cell_margins(cell, left_pt: float = 8, right_pt: float = 8, top_pt: float = 4, bottom_pt: float = 4) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.set("marL", str(int(Pt(left_pt))))
    tcPr.set("marR", str(int(Pt(right_pt))))
    tcPr.set("marT", str(int(Pt(top_pt))))
    tcPr.set("marB", str(int(Pt(bottom_pt))))


def _set_cell_borders(cell, hex_color: str, width_pt: float = 0.5) -> None:
    """Set thin clean borders on all four edges of a PowerPoint table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    hex_clean = hex_color.lstrip("#").upper()
    width_emu = str(int(Pt(width_pt)))

    for edge in ("lnL", "lnR", "lnT", "lnB"):
        existing = tcPr.find(qn(f"a:{edge}"))
        if existing is not None:
            tcPr.remove(existing)
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", width_emu)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solid_fill = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", hex_clean)
        solid_fill.append(srgb)
        ln.append(solid_fill)
        prst_dash = OxmlElement("a:prstDash")
        prst_dash.set("val", "solid")
        ln.append(prst_dash)
        tcPr.append(ln)


def _add_textbox(
    slide,
    left: int,
    top: int,
    width: int,
    height: int,
    text: str,
    font_size: float = 12,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = RGBColor(26, 32, 44),
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin_lr: float = 0.05,
    margin_tb: float = 0.03,
):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)

    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = FONT_FAMILY
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb


def _add_header_bar(
    slide,
    slide_w: int,
    theme: ClinicalTheme,
    title: str,
    subtitle: str,
    slide_num: int,
    using_template: bool,
    header_text: str = "",
) -> int:
    """Render the slide top header bar (with optional micro-header) and return y below it (EMUs)."""
    clean_header = (header_text or "").strip()

    if using_template:
        # Optional subtle micro-header above the inset banner so title/slide# never overlap
        if clean_header:
            _add_textbox(
                slide,
                Inches(0.45),
                Inches(0.06),
                slide_w - Inches(0.90),
                Inches(0.22),
                clean_header,
                font_size=8.5,
                bold=False,
                color=_rgb(theme.muted_rgb),
                align=PP_ALIGN.LEFT,
                valign=MSO_ANCHOR.MIDDLE,
                margin_lr=0.0,
                margin_tb=0.0,
            )

        # Inset rounded banner so hospital master logos/margins stay intact
        margin_x = Inches(0.42)
        bar_top = Inches(0.32)
        bar_w = slide_w - 2 * margin_x
        bar_h = Inches(0.68)
        bar = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, bar_top, bar_w, bar_h
        )
        bar.adjustments[0] = 0.08
        content_left = margin_x + Inches(0.22)
        num_right = margin_x + bar_w - Inches(0.18)
    else:
        bar_top = 0
        bar_w = slide_w
        bar_h = Inches(0.84) if clean_header else Inches(0.76)
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, bar_top, bar_w, bar_h)
        content_left = Inches(0.45)
        num_right = slide_w - Inches(0.42)

    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(theme.primary_rgb)
    _set_no_line(bar)

    # Thin accent strip beneath the header bar in standalone mode
    if not using_template:
        accent_h = Inches(0.05)
        accent_bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, 0, bar_top + bar_h, slide_w, accent_h
        )
        accent_bar.fill.solid()
        accent_bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        _set_no_line(accent_bar)
        bottom_y = bar_top + bar_h + accent_h + Inches(0.16 if clean_header else 0.18)
    else:
        bottom_y = bar_top + bar_h + Inches(0.16)

    # Slide number pill/text on the right
    num_w = Inches(1.1)
    _add_textbox(
        slide,
        num_right - num_w,
        bar_top + Inches(0.14),
        num_w,
        bar_h - Inches(0.24),
        f"Slide {slide_num}",
        font_size=11,
        bold=True,
        color=LIGHT_TEXT_RGB,
        align=PP_ALIGN.RIGHT,
        valign=MSO_ANCHOR.MIDDLE,
        margin_lr=0.02,
        margin_tb=0.0,
    )

    text_w = (num_right - num_w) - content_left - Inches(0.15)

    # In standalone mode, place optional custom micro-header crisply at top of the header bar
    if clean_header and not using_template:
        _add_textbox(
            slide,
            content_left,
            bar_top + Inches(0.04),
            text_w,
            Inches(0.20),
            clean_header,
            font_size=8.5,
            bold=False,
            color=LIGHT_TEXT_RGB,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.MIDDLE,
            margin_lr=0.0,
            margin_tb=0.0,
        )
        title_top = bar_top + Inches(0.24)
        title_h = bar_h - Inches(0.28)
    else:
        title_top = bar_top + Inches(0.06)
        title_h = bar_h - Inches(0.12)

    # Header Title + optional Subtitle
    tb = slide.shapes.add_textbox(content_left, title_top, text_w, title_h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run_title = p.add_run()
    run_title.text = title.strip() or "Case"
    run_title.font.name = FONT_FAMILY
    run_title.font.size = Pt(20)
    run_title.font.bold = True
    run_title.font.color.rgb = WHITE_RGB

    if subtitle.strip():
        run_sep = p.add_run()
        run_sep.text = "   |   "
        run_sep.font.name = FONT_FAMILY
        run_sep.font.size = Pt(14)
        run_sep.font.color.rgb = LIGHT_TEXT_RGB

        run_sub = p.add_run()
        run_sub.text = subtitle.strip()
        run_sub.font.name = FONT_FAMILY
        run_sub.font.size = Pt(14)
        run_sub.font.bold = False
        run_sub.font.color.rgb = LIGHT_TEXT_RGB

    return int(bottom_y)


def _add_footer_bar(
    slide,
    slide_w: int,
    slide_h: int,
    theme: ClinicalTheme,
    footer_text: str,
) -> None:
    """Render an optional subtle bottom-left hospital/conference footer text box."""
    clean_footer = (footer_text or "").strip()
    if not clean_footer:
        return

    footer_h = Inches(0.28)
    footer_top = slide_h - Inches(0.35)
    footer_w = max(Inches(4.0), slide_w - Inches(2.2))
    _add_textbox(
        slide,
        Inches(0.45),
        footer_top,
        footer_w,
        footer_h,
        clean_footer,
        font_size=8.5,
        bold=False,
        color=_rgb(theme.muted_rgb),
        align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.MIDDLE,
        margin_lr=0.0,
        margin_tb=0.0,
    )


def _add_title_slide(
    prs: Presentation,
    layout,
    conference: ConferenceSettings,
    case_count: int,
    theme: ClinicalTheme,
    using_template: bool,
) -> None:
    """Create the executive clinical title slide."""
    slide = prs.slides.add_slide(layout)
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)

    if not using_template:
        _set_slide_bg(slide, _rgb(theme.soft_surface_rgb))

        # Left vertical primary + accent bars
        left_bar_w = Inches(0.32)
        primary_bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, 0, 0, left_bar_w, slide_h
        )
        primary_bar.fill.solid()
        primary_bar.fill.fore_color.rgb = _rgb(theme.primary_rgb)
        _set_no_line(primary_bar)

        accent_bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, left_bar_w, 0, Inches(0.08), slide_h
        )
        accent_bar.fill.solid()
        accent_bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        _set_no_line(accent_bar)

    # Main content area (cleanly inset so template masters remain unobstructed)
    content_x = Inches(1.05)
    content_w = slide_w - Inches(2.0)

    # Eyebrow label
    _add_textbox(
        slide,
        content_x,
        int(slide_h * 0.19),
        content_w,
        Inches(0.35),
        "BREAST PATHOLOGY  •  MULTIDISCIPLINARY CONFERENCE",
        font_size=12,
        bold=True,
        color=_rgb(theme.accent_rgb),
        margin_lr=0.0,
        margin_tb=0.0,
    )

    # Conference Title
    title_text = conference.title.strip() or "Multidisciplinary Breast Tumor Board"
    _add_textbox(
        slide,
        content_x,
        int(slide_h * 0.25),
        content_w,
        Inches(1.45),
        title_text,
        font_size=38,
        bold=True,
        color=_rgb(theme.primary_rgb),
        valign=MSO_ANCHOR.TOP,
        margin_lr=0.0,
        margin_tb=0.0,
    )

    # Accent horizontal divider
    rule_y = int(slide_h * 0.48)
    rule = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, content_x, rule_y, Inches(2.6), Inches(0.06)
    )
    rule.fill.solid()
    rule.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    _set_no_line(rule)

    # Institution / Department
    meta_y = rule_y + Inches(0.28)
    if conference.institution.strip():
        _add_textbox(
            slide,
            content_x,
            meta_y,
            content_w,
            Inches(0.48),
            conference.institution.strip(),
            font_size=20,
            bold=False,
            color=_rgb(theme.text_rgb),
            margin_lr=0.0,
            margin_tb=0.0,
        )
        meta_y += Inches(0.54)

    # Date & Presenter
    meta_parts = [p for p in (conference.date.strip(), conference.presenter.strip()) if p]
    if meta_parts:
        _add_textbox(
            slide,
            content_x,
            meta_y,
            content_w,
            Inches(0.42),
            "   •   ".join(meta_parts),
            font_size=15,
            bold=False,
            color=_rgb(theme.muted_rgb),
            margin_lr=0.0,
            margin_tb=0.0,
        )
        meta_y += Inches(0.58)

    # Case count summary badge
    badge_label = f"{case_count} {'Case' if case_count == 1 else 'Cases'} Scheduled for Review"
    badge_w = Inches(3.2)
    badge_h = Inches(0.46)
    badge = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, content_x, meta_y + Inches(0.08), badge_w, badge_h
    )
    badge.adjustments[0] = 0.35
    badge.fill.solid()
    badge.fill.fore_color.rgb = _rgb(theme.badge_bg_rgb)
    _set_no_line(badge)

    tf = badge.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = badge_label
    run.font.name = FONT_FAMILY
    run.font.size = Pt(13)
    run.font.bold = True
    run.font.color.rgb = WHITE_RGB

    # Subtle footer
    _add_textbox(
        slide,
        content_x,
        slide_h - Inches(0.62),
        content_w,
        Inches(0.32),
        "De-identified Pathology Summary  •  Prepared Offline with TumorBoard Mate",
        font_size=10,
        color=_rgb(theme.muted_rgb),
        margin_lr=0.0,
        margin_tb=0.0,
    )


def _estimate_lines(text: str, chars_per_line: int) -> int:
    if not text:
        return 1
    lines = 0
    for para in text.splitlines() or [""]:
        lines += max(1, math.ceil(len(para) / max(1, chars_per_line)))
    return max(1, lines)


def _add_case_summary_slide(
    prs: Presentation,
    layout,
    case: CaseItem,
    theme: ClinicalTheme,
    slide_num: int,
    using_template: bool,
    header_text: str = "",
    footer_text: str = "",
) -> None:
    """Render the structured pathology summary and biomarker profile slide for a single case."""
    slide = prs.slides.add_slide(layout)
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)

    if not using_template:
        _set_slide_bg(slide, _rgb(theme.soft_surface_rgb))

    y_cursor = _add_header_bar(
        slide,
        slide_w,
        theme,
        title=case.case_label.strip() or "Case",
        subtitle=case.specimen.strip(),
        slide_num=slide_num,
        using_template=using_template,
        header_text=header_text,
    )
    _add_footer_bar(slide, slide_w, slide_h, theme, footer_text)

    margin_x = Inches(0.45)
    content_w = slide_w - 2 * margin_x
    bottom_margin = Inches(0.42 if (footer_text or "").strip() else 0.35)

    # Optional Clinical / Imaging Context strip
    if case.clinical_context.strip():
        ctx_text = case.clinical_context.strip()
        ctx_lines = _estimate_lines(ctx_text, 105)
        ctx_h = Inches(min(0.92, max(0.52, 0.24 + ctx_lines * 0.20)))

        ctx_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, y_cursor, content_w, ctx_h
        )
        ctx_card.adjustments[0] = 0.08
        ctx_card.fill.solid()
        ctx_card.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
        ctx_card.line.color.rgb = _rgb(theme.border_rgb)
        ctx_card.line.width = Pt(0.75)

        # Left accent strip on context card
        ctx_accent = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, margin_x, y_cursor, Inches(0.08), ctx_h
        )
        ctx_accent.fill.solid()
        ctx_accent.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        _set_no_line(ctx_accent)

        tb = slide.shapes.add_textbox(
            margin_x + Inches(0.18),
            y_cursor + Inches(0.05),
            content_w - Inches(0.28),
            ctx_h - Inches(0.10),
        )
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0

        p = tf.paragraphs[0]
        r_lbl = p.add_run()
        r_lbl.text = "CLINICAL / IMAGING CONTEXT:  "
        r_lbl.font.name = FONT_FAMILY
        r_lbl.font.size = Pt(10.5)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = _rgb(theme.primary_rgb)

        r_val = p.add_run()
        r_val.text = ctx_text
        r_val.font.name = FONT_FAMILY
        r_val.font.size = Pt(11)
        r_val.font.color.rgb = _rgb(theme.text_rgb)

        y_cursor += int(ctx_h) + int(Inches(0.14))

    # Optional Key Takeaway / Discussion strip at the bottom
    body_bottom = slide_h - int(bottom_margin)
    if case.key_takeaway.strip():
        tk_text = case.key_takeaway.strip()
        tk_lines = _estimate_lines(tk_text, 108)
        tk_h = int(Inches(min(1.05, max(0.62, 0.28 + tk_lines * 0.20))))
        tk_top = body_bottom - tk_h

        tk_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, tk_top, content_w, tk_h
        )
        tk_card.adjustments[0] = 0.08
        tk_card.fill.solid()
        tk_card.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
        tk_card.line.color.rgb = _rgb(theme.accent_rgb)
        tk_card.line.width = Pt(1.25)

        tk_bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, margin_x, tk_top, Inches(0.10), tk_h
        )
        tk_bar.fill.solid()
        tk_bar.fill.fore_color.rgb = _rgb(theme.primary_rgb)
        _set_no_line(tk_bar)

        tb = slide.shapes.add_textbox(
            margin_x + Inches(0.20),
            tk_top + Inches(0.06),
            content_w - Inches(0.30),
            tk_h - Inches(0.12),
        )
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0

        p = tf.paragraphs[0]
        r_lbl = p.add_run()
        r_lbl.text = "KEY TAKEAWAY / DISCUSSION:  "
        r_lbl.font.name = FONT_FAMILY
        r_lbl.font.size = Pt(10.5)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = _rgb(theme.primary_rgb)

        r_val = p.add_run()
        r_val.text = tk_text
        r_val.font.name = FONT_FAMILY
        r_val.font.size = Pt(11.5)
        r_val.font.bold = False
        r_val.font.color.rgb = _rgb(theme.text_rgb)

        body_bottom = tk_top - int(Inches(0.14))

    # Main 2-column body geometry: Left (~62%), Gutter (~4%), Right (~34%)
    body_h = max(int(Inches(2.5)), body_bottom - y_cursor)
    left_w = int(content_w * 0.625)
    gutter_w = int(content_w * 0.030)
    right_x = int(margin_x) + left_w + gutter_w
    right_w = int(content_w) - left_w - gutter_w

    # --- LEFT COLUMN: Structured Pathology Summary Table ---
    section_hdr_h = int(Inches(0.32))
    _add_textbox(
        slide,
        margin_x,
        y_cursor,
        left_w,
        section_hdr_h,
        "PATHOLOGY SUMMARY",
        font_size=11,
        bold=True,
        color=_rgb(theme.primary_rgb),
        valign=MSO_ANCHOR.BOTTOM,
        margin_lr=0.02,
        margin_tb=0.02,
    )

    table_top = y_cursor + section_hdr_h + int(Inches(0.05))
    table_h = body_h - section_hdr_h - int(Inches(0.05))

    all_rows: List[Tuple[str, str]] = [
        ("Primary Diagnosis", case.primary_diagnosis.strip()),
        ("Specimen", case.specimen.strip()),
        ("Nottingham Grade", case.nottingham_grade.strip()),
        ("Tumor Size", case.tumor_size.strip()),
        ("DCIS", case.dcis.strip()),
        ("LVI", case.lvi.strip()),
        ("Margins", case.margins.strip()),
        ("Lymph Nodes", case.lymph_nodes.strip()),
        ("pTNM Stage", case.ptnm_stage.strip()),
        ("Prior Biopsy / Tx", case.prior_biopsy_tx.strip()),
    ]
    populated_rows = [(label, val) for label, val in all_rows if val]

    if not populated_rows:
        # Subtle placeholder card instead of a 0-row table
        empty_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, table_top, left_w, min(table_h, int(Inches(1.4)))
        )
        empty_card.adjustments[0] = 0.06
        empty_card.fill.solid()
        empty_card.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
        empty_card.line.color.rgb = _rgb(theme.border_rgb)
        empty_card.line.width = Pt(0.75)

        tf = empty_card.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = "No pathology summary fields entered."
        run.font.name = FONT_FAMILY
        run.font.size = Pt(12)
        run.font.italic = True
        run.font.color.rgb = _rgb(theme.muted_rgb)
    else:
        n_rows = len(populated_rows)
        # Choose clean font size based on density
        if n_rows <= 6:
            font_pt = 12.0
        elif n_rows <= 8:
            font_pt = 11.0
        else:
            font_pt = 10.5

        total_chars = sum(len(v) for _, v in populated_rows)
        if total_chars > 520:
            font_pt = min(font_pt, 10.0)

        # Estimate proportional row weights so multi-line values get extra height
        weights = [max(1.0, float(_estimate_lines(val, 52))) for _, val in populated_rows]
        weight_sum = sum(weights)

        # Cap total table height when few rows exist so rows don't look stretched
        max_natural_h = int(Inches(0.62 * n_rows + 0.15 * max(0.0, weight_sum - n_rows)))
        actual_table_h = min(table_h, max_natural_h) if n_rows <= 5 else table_h

        tbl_shape = slide.shapes.add_table(
            n_rows, 2, margin_x, table_top, left_w, actual_table_h
        )
        table = tbl_shape.table
        table.first_row = False
        table.horz_banding = False

        label_col_w = int(left_w * 0.28)
        value_col_w = left_w - label_col_w
        table.columns[0].width = label_col_w
        table.columns[1].width = value_col_w

        for idx, ((label, value), weight) in enumerate(zip(populated_rows, weights)):
            row = table.rows[idx]
            row.height = max(int(Inches(0.32)), int(actual_table_h * (weight / weight_sum)))

            row_bg = _rgb(theme.card_bg_rgb) if idx % 2 == 0 else _rgb(theme.soft_surface_rgb)

            # Label cell
            c0 = row.cells[0]
            c0.vertical_anchor = MSO_ANCHOR.MIDDLE
            c0.fill.solid()
            c0.fill.fore_color.rgb = row_bg
            _set_cell_margins(c0, left_pt=9, right_pt=6, top_pt=3, bottom_pt=3)
            _set_cell_borders(c0, theme.border_hex, width_pt=0.5)

            p0 = c0.text_frame.paragraphs[0]
            p0.alignment = PP_ALIGN.LEFT
            r0 = p0.add_run()
            r0.text = label
            r0.font.name = FONT_FAMILY
            r0.font.size = Pt(font_pt - 0.5)
            r0.font.bold = True
            r0.font.color.rgb = _rgb(theme.primary_rgb)

            # Value cell
            c1 = row.cells[1]
            c1.vertical_anchor = MSO_ANCHOR.MIDDLE
            c1.fill.solid()
            c1.fill.fore_color.rgb = row_bg
            _set_cell_margins(c1, left_pt=8, right_pt=9, top_pt=3, bottom_pt=3)
            _set_cell_borders(c1, theme.border_hex, width_pt=0.5)

            p1 = c1.text_frame.paragraphs[0]
            p1.alignment = PP_ALIGN.LEFT
            r1 = p1.add_run()
            r1.text = value
            r1.font.name = FONT_FAMILY
            r1.font.size = Pt(font_pt)
            r1.font.bold = (label == "Primary Diagnosis")
            r1.font.color.rgb = _rgb(theme.text_rgb)

    # --- RIGHT COLUMN: Biomarker Profile Panel ---
    _add_textbox(
        slide,
        right_x,
        y_cursor,
        right_w,
        section_hdr_h,
        "BIOMARKER PROFILE",
        font_size=11,
        bold=True,
        color=_rgb(theme.primary_rgb),
        valign=MSO_ANCHOR.BOTTOM,
        margin_lr=0.02,
        margin_tb=0.02,
    )

    bio_top = table_top
    bio_h = table_h
    bm = case.biomarkers

    # Subtle color-coded left accent bars for clinical scannability
    bio_entries: List[Tuple[str, str, RGBColor]] = [
        ("ER", bm.er.strip(), _rgb(theme.primary_rgb)),
        ("PR", bm.pr.strip(), _rgb(theme.accent_rgb)),
        ("HER2 IHC / ISH", bm.her2.strip(), RGBColor(107, 70, 193)),
        ("Ki-67", bm.ki67.strip(), RGBColor(44, 122, 123)),
        ("Additional IHC", bm.additional_ihc.strip(), _rgb(theme.muted_rgb)),
    ]
    populated_bio = [(lbl, val, col) for lbl, val, col in bio_entries if val]

    if not populated_bio:
        empty_bio = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, right_x, bio_top, right_w, min(bio_h, int(Inches(1.4)))
        )
        empty_bio.adjustments[0] = 0.06
        empty_bio.fill.solid()
        empty_bio.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
        empty_bio.line.color.rgb = _rgb(theme.border_rgb)
        empty_bio.line.width = Pt(0.75)

        tf = empty_bio.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = "No biomarkers entered"
        run.font.name = FONT_FAMILY
        run.font.size = Pt(12)
        run.font.italic = True
        run.font.color.rgb = _rgb(theme.muted_rgb)
    else:
        n_bio = len(populated_bio)
        gap_y = int(Inches(0.11))
        total_gap = gap_y * max(0, n_bio - 1)
        avail_h = max(int(Inches(1.0)), bio_h - total_gap)

        # Estimate card height weights so longer HER2/Additional IHC entries get more space
        bio_weights = [max(1.0, 0.75 + 0.55 * _estimate_lines(val, 34)) for _, val, _ in populated_bio]
        bio_w_sum = sum(bio_weights)

        # Avoid overly tall cards when only 1–2 biomarkers are entered
        max_card_h = int(Inches(1.25))
        card_y = bio_top

        for (lbl, val, accent_col), w_factor in zip(populated_bio, bio_weights):
            prop_h = int(avail_h * (w_factor / bio_w_sum))
            card_h = min(max_card_h, max(int(Inches(0.62)), prop_h))

            card = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, right_x, card_y, right_w, card_h
            )
            card.adjustments[0] = 0.08
            card.fill.solid()
            card.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
            card.line.color.rgb = _rgb(theme.border_rgb)
            card.line.width = Pt(0.75)

            # Left color-coded accent bar
            accent_strip = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, right_x, card_y, Inches(0.08), card_h
            )
            accent_strip.fill.solid()
            accent_strip.fill.fore_color.rgb = accent_col
            _set_no_line(accent_strip)

            # Biomarker label & value inside card
            tb = slide.shapes.add_textbox(
                right_x + Inches(0.16),
                card_y + Inches(0.05),
                right_w - Inches(0.24),
                card_h - Inches(0.10),
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = 0
            tf.margin_right = 0
            tf.margin_top = 0
            tf.margin_bottom = 0

            p_lbl = tf.paragraphs[0]
            r_lbl = p_lbl.add_run()
            r_lbl.text = lbl.upper()
            r_lbl.font.name = FONT_FAMILY
            r_lbl.font.size = Pt(9.5)
            r_lbl.font.bold = True
            r_lbl.font.color.rgb = accent_col

            p_val = tf.add_paragraph()
            p_val.space_before = Pt(2)
            r_val = p_val.add_run()
            r_val.text = val
            r_val.font.name = FONT_FAMILY
            r_val.font.size = Pt(11.5 if n_bio <= 4 else 10.5)
            r_val.font.bold = True if lbl in ("ER", "PR", "HER2 IHC / ISH") else False
            r_val.font.color.rgb = _rgb(theme.text_rgb)

            card_y += card_h + gap_y


def _compute_photo_slots(
    count: int, left: int, top: int, width: int, height: int
) -> List[Tuple[int, int, int, int]]:
    """Return list of (x, y, w, h) EMUs for 1, 2, 3, or 4 photomicrographs."""
    gap_x = int(Inches(0.26))
    gap_y = int(Inches(0.22))

    if count == 1:
        slot_w = int(width * 0.86)
        slot_x = left + (width - slot_w) // 2
        return [(slot_x, top, slot_w, height)]

    if count == 2:
        slot_w = (width - gap_x) // 2
        return [
            (left, top, slot_w, height),
            (left + slot_w + gap_x, top, slot_w, height),
        ]

    if count == 3:
        # Clean 1 large left + 2 stacked right layout
        left_w = int((width - gap_x) * 0.54)
        right_w = width - gap_x - left_w
        half_h = (height - gap_y) // 2
        right_x = left + left_w + gap_x
        return [
            (left, top, left_w, height),
            (right_x, top, right_w, half_h),
            (right_x, top + half_h + gap_y, right_w, height - half_h - gap_y),
        ]

    # 4 photos: 2x2 grid
    slot_w = (width - gap_x) // 2
    slot_h = (height - gap_y) // 2
    return [
        (left, top, slot_w, slot_h),
        (left + slot_w + gap_x, top, width - slot_w - gap_x, slot_h),
        (left, top + slot_h + gap_y, slot_w, height - slot_h - gap_y),
        (
            left + slot_w + gap_x,
            top + slot_h + gap_y,
            width - slot_w - gap_x,
            height - slot_h - gap_y,
        ),
    ]


def _extract_valid_photos(case: CaseItem) -> List[Tuple[PhotomicrographItem, bytes]]:
    """Decode all valid photomicrograph data URLs on a case in memory."""
    valid_photos: List[Tuple[PhotomicrographItem, bytes]] = []
    for photo in case.photos:
        if not photo.image_data_url or not photo.image_data_url.strip():
            continue
        try:
            raw_bytes = decode_data_url(photo.image_data_url)
            valid_photos.append((photo, raw_bytes))
        except ValueError:
            continue
    return valid_photos


def _render_photo_into_slot(
    slide,
    photo: PhotomicrographItem,
    raw_bytes: bytes,
    sx: int,
    sy: int,
    sw: int,
    sh: int,
    theme: ClinicalTheme,
    compact: bool = False,
) -> None:
    """Render a single photomicrograph with frame, baked annotations, stain pill, and caption."""
    has_caption = bool(photo.caption.strip())
    caption_h = int(Inches(0.32 if compact else 0.40)) if has_caption else 0
    caption_gap = int(Inches(0.04 if compact else 0.06)) if has_caption else 0
    frame_h = max(int(Inches(0.85)), sh - caption_h - caption_gap)

    # Clean subtle frame backing (ensures Full Field 'contain' sits on crisp surface)
    frame = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, sx, sy, sw, frame_h)
    frame.fill.solid()
    frame.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
    frame.line.color.rgb = _rgb(theme.border_rgb)
    frame.line.width = Pt(0.85)

    # Inset slightly for 'contain' mode; edge-to-edge for 'cover' mode
    pad = int(Inches(0.04 if compact else 0.05)) if photo.fit_mode == "contain" else int(Inches(0.01))
    inner_x = sx + pad
    inner_y = sy + pad
    inner_w = max(int(Inches(0.4)), sw - 2 * pad)
    inner_h = max(int(Inches(0.4)), frame_h - 2 * pad)

    img_buf, ox, oy, draw_w, draw_h = prepare_image_for_slot(
        raw_bytes,
        inner_w,
        inner_h,
        fit_mode=photo.fit_mode,
        annotations=photo.annotations,
    )
    slide.shapes.add_picture(
        img_buf,
        Emu(inner_x + ox),
        Emu(inner_y + oy),
        width=Emu(draw_w),
        height=Emu(draw_h),
    )

    # Stain • Magnification pill badge overlay at top-left of image frame
    badge_parts = [p for p in (photo.stain.strip(), photo.magnification.strip()) if p]
    if badge_parts:
        badge_text = " • ".join(badge_parts)
        est_w_in = max(0.80, min(3.2, 0.30 + len(badge_text) * 0.084))
        badge_w = min(int(Inches(est_w_in)), sw - int(Inches(0.20)))
        badge_h = int(Inches(0.26 if compact else 0.30))
        badge_x = sx + int(Inches(0.10))
        badge_y = sy + int(Inches(0.10))

        pill = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, badge_x, badge_y, badge_w, badge_h
        )
        pill.adjustments[0] = 0.45
        pill.fill.solid()
        pill.fill.fore_color.rgb = _rgb(theme.badge_bg_rgb)
        pill.line.color.rgb = WHITE_RGB
        pill.line.width = Pt(0.75)

        ptf = pill.text_frame
        ptf.word_wrap = False
        ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
        ptf.margin_left = Inches(0.07)
        ptf.margin_right = Inches(0.07)
        ptf.margin_top = 0
        ptf.margin_bottom = 0
        pp = ptf.paragraphs[0]
        pp.alignment = PP_ALIGN.CENTER
        prun = pp.add_run()
        prun.text = badge_text
        prun.font.name = FONT_FAMILY
        prun.font.size = Pt(9 if compact else 10)
        prun.font.bold = True
        prun.font.color.rgb = WHITE_RGB

    # Optional caption strip below image frame
    if has_caption:
        _add_textbox(
            slide,
            sx,
            sy + frame_h + caption_gap,
            sw,
            caption_h,
            photo.caption.strip(),
            font_size=9 if compact else 10,
            bold=False,
            color=_rgb(theme.text_rgb),
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.TOP,
            margin_lr=0.03,
            margin_tb=0.01,
        )


def _add_combined_case_slide(
    prs: Presentation,
    layout,
    case: CaseItem,
    slide_photos: List[Tuple[PhotomicrographItem, bytes]],
    theme: ClinicalTheme,
    slide_num: int,
    using_template: bool,
    header_text: str = "",
    footer_text: str = "",
) -> None:
    """Render a 1-slide Combined Case layout: compact pathology + biomarkers left, 1–2 photos right."""
    slide = prs.slides.add_slide(layout)
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)

    if not using_template:
        _set_slide_bg(slide, _rgb(theme.soft_surface_rgb))

    y_cursor = _add_header_bar(
        slide,
        slide_w,
        theme,
        title=case.case_label.strip() or "Case",
        subtitle=case.specimen.strip(),
        slide_num=slide_num,
        using_template=using_template,
        header_text=header_text,
    )
    _add_footer_bar(slide, slide_w, slide_h, theme, footer_text)

    margin_x = int(Inches(0.45))
    content_w = slide_w - 2 * margin_x
    bottom_margin = int(Inches(0.42 if (footer_text or "").strip() else 0.32))

    # Optional compact Clinical / Imaging Context strip across full width
    if case.clinical_context.strip():
        ctx_text = case.clinical_context.strip()
        ctx_lines = _estimate_lines(ctx_text, 118)
        ctx_h = int(Inches(min(0.72, max(0.44, 0.18 + ctx_lines * 0.18))))

        ctx_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, y_cursor, content_w, ctx_h
        )
        ctx_card.adjustments[0] = 0.08
        ctx_card.fill.solid()
        ctx_card.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
        ctx_card.line.color.rgb = _rgb(theme.border_rgb)
        ctx_card.line.width = Pt(0.75)

        ctx_accent = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, margin_x, y_cursor, Inches(0.07), ctx_h
        )
        ctx_accent.fill.solid()
        ctx_accent.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        _set_no_line(ctx_accent)

        tb = slide.shapes.add_textbox(
            margin_x + Inches(0.16),
            y_cursor + Inches(0.04),
            content_w - Inches(0.24),
            ctx_h - Inches(0.08),
        )
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0

        p = tf.paragraphs[0]
        r_lbl = p.add_run()
        r_lbl.text = "CLINICAL / IMAGING:  "
        r_lbl.font.name = FONT_FAMILY
        r_lbl.font.size = Pt(9.5)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = _rgb(theme.primary_rgb)

        r_val = p.add_run()
        r_val.text = ctx_text
        r_val.font.name = FONT_FAMILY
        r_val.font.size = Pt(10)
        r_val.font.color.rgb = _rgb(theme.text_rgb)

        y_cursor += ctx_h + int(Inches(0.11))

    body_bottom = slide_h - bottom_margin
    body_h = max(int(Inches(2.8)), body_bottom - y_cursor)

    # Split 50% Left (Pathology + Biomarkers + Takeaway) / 47% Right (1–2 Photos)
    left_w = int(content_w * 0.50)
    gutter_w = int(content_w * 0.03)
    right_x = margin_x + left_w + gutter_w
    right_w = content_w - left_w - gutter_w

    # --- LEFT COLUMN: Reserve bottom-left Key Takeaway & Biomarker Summary Strip ---
    left_bottom = body_bottom

    if case.key_takeaway.strip():
        tk_text = case.key_takeaway.strip()
        tk_lines = _estimate_lines(tk_text, 58)
        tk_h = int(Inches(min(0.86, max(0.50, 0.20 + tk_lines * 0.17))))
        tk_top = left_bottom - tk_h

        tk_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, tk_top, left_w, tk_h
        )
        tk_card.adjustments[0] = 0.08
        tk_card.fill.solid()
        tk_card.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
        tk_card.line.color.rgb = _rgb(theme.accent_rgb)
        tk_card.line.width = Pt(1.1)

        tk_bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, margin_x, tk_top, Inches(0.08), tk_h
        )
        tk_bar.fill.solid()
        tk_bar.fill.fore_color.rgb = _rgb(theme.primary_rgb)
        _set_no_line(tk_bar)

        tb = slide.shapes.add_textbox(
            margin_x + Inches(0.16),
            tk_top + Inches(0.04),
            left_w - Inches(0.24),
            tk_h - Inches(0.08),
        )
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0

        p = tf.paragraphs[0]
        r_lbl = p.add_run()
        r_lbl.text = "KEY TAKEAWAY:  "
        r_lbl.font.name = FONT_FAMILY
        r_lbl.font.size = Pt(9.5)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = _rgb(theme.primary_rgb)

        r_val = p.add_run()
        r_val.text = tk_text
        r_val.font.name = FONT_FAMILY
        r_val.font.size = Pt(10)
        r_val.font.color.rgb = _rgb(theme.text_rgb)

        left_bottom = tk_top - int(Inches(0.10))

    # Compact Biomarker summary strip
    bm = case.biomarkers
    bio_entries: List[Tuple[str, str]] = [
        ("ER", bm.er.strip()),
        ("PR", bm.pr.strip()),
        ("HER2", bm.her2.strip()),
        ("Ki-67", bm.ki67.strip()),
        ("Additional IHC", bm.additional_ihc.strip()),
    ]
    populated_bio = [(lbl, val) for lbl, val in bio_entries if val]

    if populated_bio:
        est_bio_lines = sum(_estimate_lines(f"{lbl}: {val}", 62) for lbl, val in populated_bio)
        bio_h = int(Inches(min(1.38, max(0.56, 0.24 + est_bio_lines * 0.175))))
        bio_top = left_bottom - bio_h

        bio_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, bio_top, left_w, bio_h
        )
        bio_card.adjustments[0] = 0.06
        bio_card.fill.solid()
        bio_card.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
        bio_card.line.color.rgb = _rgb(theme.border_rgb)
        bio_card.line.width = Pt(0.75)

        bio_accent = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, margin_x, bio_top, Inches(0.08), bio_h
        )
        bio_accent.fill.solid()
        bio_accent.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        _set_no_line(bio_accent)

        btb = slide.shapes.add_textbox(
            margin_x + Inches(0.16),
            bio_top + Inches(0.04),
            left_w - Inches(0.24),
            bio_h - Inches(0.08),
        )
        btf = btb.text_frame
        btf.word_wrap = True
        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        btf.margin_left = 0
        btf.margin_right = 0
        btf.margin_top = 0
        btf.margin_bottom = 0

        p_hdr = btf.paragraphs[0]
        r_hdr = p_hdr.add_run()
        r_hdr.text = "BIOMARKER PROFILE"
        r_hdr.font.name = FONT_FAMILY
        r_hdr.font.size = Pt(8.5)
        r_hdr.font.bold = True
        r_hdr.font.color.rgb = _rgb(theme.primary_rgb)

        bio_font = 9.5 if len(populated_bio) <= 4 else 9.0
        for lbl, val in populated_bio:
            pb = btf.add_paragraph()
            pb.space_before = Pt(1)
            rl = pb.add_run()
            rl.text = f"{lbl}: "
            rl.font.name = FONT_FAMILY
            rl.font.size = Pt(bio_font)
            rl.font.bold = True
            rl.font.color.rgb = _rgb(theme.primary_rgb)

            rv = pb.add_run()
            rv.text = val
            rv.font.name = FONT_FAMILY
            rv.font.size = Pt(bio_font)
            rv.font.bold = False
            rv.font.color.rgb = _rgb(theme.text_rgb)

        left_bottom = bio_top - int(Inches(0.10))

    # Compact Structured Pathology Table in upper-left
    section_hdr_h = int(Inches(0.26))
    _add_textbox(
        slide,
        margin_x,
        y_cursor,
        left_w,
        section_hdr_h,
        "PATHOLOGY SUMMARY",
        font_size=10,
        bold=True,
        color=_rgb(theme.primary_rgb),
        valign=MSO_ANCHOR.BOTTOM,
        margin_lr=0.02,
        margin_tb=0.01,
    )

    table_top = y_cursor + section_hdr_h + int(Inches(0.04))
    table_h = max(int(Inches(1.2)), left_bottom - table_top)

    all_rows: List[Tuple[str, str]] = [
        ("Primary Diagnosis", case.primary_diagnosis.strip()),
        ("Specimen", case.specimen.strip()),
        ("Nottingham Grade", case.nottingham_grade.strip()),
        ("Tumor Size", case.tumor_size.strip()),
        ("DCIS", case.dcis.strip()),
        ("LVI", case.lvi.strip()),
        ("Margins", case.margins.strip()),
        ("Lymph Nodes", case.lymph_nodes.strip()),
        ("pTNM Stage", case.ptnm_stage.strip()),
        ("Prior Biopsy / Tx", case.prior_biopsy_tx.strip()),
    ]
    populated_rows = [(label, val) for label, val in all_rows if val]

    if not populated_rows:
        empty_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, margin_x, table_top, left_w, min(table_h, int(Inches(1.2)))
        )
        empty_card.adjustments[0] = 0.06
        empty_card.fill.solid()
        empty_card.fill.fore_color.rgb = _rgb(theme.card_bg_rgb)
        empty_card.line.color.rgb = _rgb(theme.border_rgb)
        empty_card.line.width = Pt(0.75)

        tf = empty_card.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = "No pathology summary fields entered."
        run.font.name = FONT_FAMILY
        run.font.size = Pt(10.5)
        run.font.italic = True
        run.font.color.rgb = _rgb(theme.muted_rgb)
    else:
        n_rows = len(populated_rows)
        if n_rows <= 5:
            font_pt = 10.5
        elif n_rows <= 8:
            font_pt = 9.5
        else:
            font_pt = 9.0

        total_chars = sum(len(v) for _, v in populated_rows)
        if total_chars > 420:
            font_pt = min(font_pt, 8.5)

        weights = [max(1.0, float(_estimate_lines(val, 40))) for _, val in populated_rows]
        weight_sum = sum(weights)

        max_natural_h = int(Inches(0.50 * n_rows + 0.12 * max(0.0, weight_sum - n_rows)))
        actual_table_h = min(table_h, max_natural_h) if n_rows <= 5 else table_h

        tbl_shape = slide.shapes.add_table(
            n_rows, 2, margin_x, table_top, left_w, actual_table_h
        )
        table = tbl_shape.table
        table.first_row = False
        table.horz_banding = False

        label_col_w = int(left_w * 0.30)
        value_col_w = left_w - label_col_w
        table.columns[0].width = label_col_w
        table.columns[1].width = value_col_w

        for idx, ((label, value), weight) in enumerate(zip(populated_rows, weights)):
            row = table.rows[idx]
            row.height = max(int(Inches(0.26)), int(actual_table_h * (weight / weight_sum)))
            row_bg = _rgb(theme.card_bg_rgb) if idx % 2 == 0 else _rgb(theme.soft_surface_rgb)

            c0 = row.cells[0]
            c0.vertical_anchor = MSO_ANCHOR.MIDDLE
            c0.fill.solid()
            c0.fill.fore_color.rgb = row_bg
            _set_cell_margins(c0, left_pt=6, right_pt=5, top_pt=2, bottom_pt=2)
            _set_cell_borders(c0, theme.border_hex, width_pt=0.5)

            p0 = c0.text_frame.paragraphs[0]
            p0.alignment = PP_ALIGN.LEFT
            r0 = p0.add_run()
            r0.text = label
            r0.font.name = FONT_FAMILY
            r0.font.size = Pt(max(8.0, font_pt - 0.5))
            r0.font.bold = True
            r0.font.color.rgb = _rgb(theme.primary_rgb)

            c1 = row.cells[1]
            c1.vertical_anchor = MSO_ANCHOR.MIDDLE
            c1.fill.solid()
            c1.fill.fore_color.rgb = row_bg
            _set_cell_margins(c1, left_pt=6, right_pt=6, top_pt=2, bottom_pt=2)
            _set_cell_borders(c1, theme.border_hex, width_pt=0.5)

            p1 = c1.text_frame.paragraphs[0]
            p1.alignment = PP_ALIGN.LEFT
            r1 = p1.add_run()
            r1.text = value
            r1.font.name = FONT_FAMILY
            r1.font.size = Pt(font_pt)
            r1.font.bold = (label == "Primary Diagnosis")
            r1.font.color.rgb = _rgb(theme.text_rgb)

    # --- RIGHT COLUMN: 1 large photo or 2 stacked photos ---
    n_photos = len(slide_photos)
    if n_photos == 1:
        photo, raw_bytes = slide_photos[0]
        _render_photo_into_slot(
            slide, photo, raw_bytes, right_x, y_cursor, right_w, body_h, theme, compact=True
        )
    elif n_photos >= 2:
        gap_y = int(Inches(0.16))
        top_h = (body_h - gap_y) // 2
        bot_h = body_h - gap_y - top_h
        p1, b1 = slide_photos[0]
        p2, b2 = slide_photos[1]
        _render_photo_into_slot(
            slide, p1, b1, right_x, y_cursor, right_w, top_h, theme, compact=True
        )
        _render_photo_into_slot(
            slide, p2, b2, right_x, y_cursor + top_h + gap_y, right_w, bot_h, theme, compact=True
        )


def _add_photomicrograph_slides(
    prs: Presentation,
    layout,
    case: CaseItem,
    theme: ClinicalTheme,
    start_slide_num: int,
    using_template: bool,
    header_text: str = "",
    footer_text: str = "",
    photos_override: List[Tuple[PhotomicrographItem, bytes]] | None = None,
    photo_index_offset: int = 0,
    total_photo_count: int | None = None,
) -> int:
    """Render 0, 1, or multiple photomicrograph slides (4 per slide) and return slides added."""
    valid_photos = (
        photos_override if photos_override is not None else _extract_valid_photos(case)
    )
    if not valid_photos:
        return 0

    local_total = len(valid_photos)
    effective_total = total_photo_count if total_photo_count is not None else local_total
    slides_added = 0
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)

    for chunk_start in range(0, local_total, PHOTOS_PER_SLIDE):
        chunk = valid_photos[chunk_start : chunk_start + PHOTOS_PER_SLIDE]
        chunk_end = chunk_start + len(chunk)
        current_slide_num = start_slide_num + slides_added

        slide = prs.slides.add_slide(layout)
        if not using_template:
            _set_slide_bg(slide, _rgb(theme.soft_surface_rgb))

        subtitle = "Photomicrographs"
        if photo_index_offset > 0 or effective_total > PHOTOS_PER_SLIDE:
            global_start = photo_index_offset + chunk_start + 1
            global_end = photo_index_offset + chunk_end
            subtitle = f"Photomicrographs (Photos {global_start}–{global_end} of {effective_total})"

        y_top = _add_header_bar(
            slide,
            slide_w,
            theme,
            title=case.case_label.strip() or "Case",
            subtitle=subtitle,
            slide_num=current_slide_num,
            using_template=using_template,
            header_text=header_text,
        )
        _add_footer_bar(slide, slide_w, slide_h, theme, footer_text)

        margin_x = int(Inches(0.45))
        bottom_margin = int(Inches(0.42 if (footer_text or "").strip() else 0.32))
        area_w = slide_w - 2 * margin_x
        area_h = max(int(Inches(2.5)), slide_h - y_top - bottom_margin)

        slots = _compute_photo_slots(len(chunk), margin_x, y_top, area_w, area_h)

        for (photo, raw_bytes), (sx, sy, sw, sh) in zip(chunk, slots):
            _render_photo_into_slot(
                slide, photo, raw_bytes, sx, sy, sw, sh, theme, compact=False
            )

        slides_added += 1

    return slides_added


def generate_deck(request: DeckRequest, template_bytes: bytes | None = None) -> bytes:
    """Generate a complete tumor board PowerPoint presentation and return raw .pptx bytes.

    Args:
        request: Validated DeckRequest containing conference settings and cases.
        template_bytes: Optional raw bytes of a hospital .pptx template. When provided,
            new slides are appended using the template's blank layout while preserving
            the template's slide master and backgrounds.
    """
    using_template = bool(template_bytes)
    if using_template:
        prs = Presentation(io.BytesIO(template_bytes))
    else:
        prs = Presentation()
        prs.slide_width = DEFAULT_SLIDE_WIDTH
        prs.slide_height = DEFAULT_SLIDE_HEIGHT

    blank_layout = _find_blank_layout(prs)
    theme = get_theme(request.conference.theme)
    header_text = request.conference.header_text
    footer_text = request.conference.footer_text
    layout_mode = (request.conference.layout_mode or "two_slide").strip().lower()

    # Continue numbering cleanly if a hospital template already has cover/intro slides
    slide_num = len(prs.slides) + 1

    if request.conference.include_title_slide:
        _add_title_slide(
            prs=prs,
            layout=blank_layout,
            conference=request.conference,
            case_count=len(request.cases),
            theme=theme,
            using_template=using_template,
        )
        slide_num += 1

    for case in request.cases:
        valid_photos = _extract_valid_photos(case)

        if layout_mode == "combined" and valid_photos:
            first_two = valid_photos[:2]
            remaining = valid_photos[2:]

            _add_combined_case_slide(
                prs=prs,
                layout=blank_layout,
                case=case,
                slide_photos=first_two,
                theme=theme,
                slide_num=slide_num,
                using_template=using_template,
                header_text=header_text,
                footer_text=footer_text,
            )
            slide_num += 1

            if remaining:
                added = _add_photomicrograph_slides(
                    prs=prs,
                    layout=blank_layout,
                    case=case,
                    theme=theme,
                    start_slide_num=slide_num,
                    using_template=using_template,
                    header_text=header_text,
                    footer_text=footer_text,
                    photos_override=remaining,
                    photo_index_offset=2,
                    total_photo_count=len(valid_photos),
                )
                slide_num += added
        else:
            _add_case_summary_slide(
                prs=prs,
                layout=blank_layout,
                case=case,
                theme=theme,
                slide_num=slide_num,
                using_template=using_template,
                header_text=header_text,
                footer_text=footer_text,
            )
            slide_num += 1

            added = _add_photomicrograph_slides(
                prs=prs,
                layout=blank_layout,
                case=case,
                theme=theme,
                start_slide_num=slide_num,
                using_template=using_template,
                header_text=header_text,
                footer_text=footer_text,
                photos_override=valid_photos,
            )
            slide_num += added

    output = io.BytesIO()
    prs.save(output)
    return output.getvalue()
