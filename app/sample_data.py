"""De-identified breast pathology sample cases with synthetic histology placeholders.

All placeholder photomicrographs are generated programmatically in memory with Pillow
so TumorBoard Mate requires zero external assets and works 100% offline.
"""

from __future__ import annotations

import base64
import copy
import io
import math
import random
from functools import lru_cache

from PIL import Image, ImageDraw, ImageFilter

from app.models import (
    BiomarkerProfile,
    CaseItem,
    ConferenceSettings,
    DeckRequest,
    PhotomicrographItem,
)


def _encode_png_data_url(img: Image.Image) -> str:
    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    return f"data:image/png;base64,{b64}"


def _make_he_image(seed: int, style: str = "ductal", size: tuple[int, int] = (560, 400)) -> str:
    """Generate a clean synthetic H&E-style pink/purple histology placeholder PNG."""
    rng = random.Random(seed)
    w, h = size
    # Soft eosinophilic stroma background
    img = Image.new("RGB", (w, h), (242, 212, 224))
    draw = ImageDraw.Draw(img)

    # Subtle fibrous collagen bands (eosin pink)
    for _ in range(42):
        y0 = rng.randint(-20, h + 20)
        y1 = y0 + rng.randint(-45, 45)
        shade = rng.randint(222, 246)
        color = (shade, max(175, shade - 42), max(195, shade - 22))
        draw.line([(0, y0), (w, y1)], fill=color, width=rng.randint(8, 22))

    if style == "ductal":
        # Infiltrating ductal nests / tubules with hematoxylin-purple nuclei
        for _ in range(18):
            cx = rng.randint(40, w - 40)
            cy = rng.randint(40, h - 40)
            rx = rng.randint(22, 54)
            ry = rng.randint(18, 42)
            draw.ellipse(
                [cx - rx, cy - ry, cx + rx, cy + ry],
                fill=(210, 152, 188),
                outline=(128, 72, 138),
                width=2,
            )
            # Central lumen in some tubules
            if rng.random() < 0.45:
                lrx = max(5, rx // 3)
                lry = max(5, ry // 3)
                draw.ellipse([cx - lrx, cy - lry, cx + lrx, cy + lry], fill=(248, 236, 242))
            # Nuclei around nest
            for _ in range(rng.randint(10, 22)):
                ang = rng.uniform(0, 2 * math.pi)
                dist = rng.uniform(0.35, 0.92)
                nx = int(cx + math.cos(ang) * rx * dist)
                ny = int(cy + math.sin(ang) * ry * dist)
                nr = rng.randint(3, 5)
                draw.ellipse([nx - nr, ny - nr, nx + nr, ny + nr], fill=(82, 42, 118))

    elif style == "lobular":
        # Single-file linear cords of small uniform cells in fibrous stroma
        for _ in range(16):
            sx = rng.randint(20, w - 120)
            sy = rng.randint(20, h - 20)
            angle = rng.uniform(-0.35, 0.35)
            n_cells = rng.randint(7, 14)
            for idx in range(n_cells):
                cx = int(sx + idx * 11 * math.cos(angle) + rng.randint(-2, 2))
                cy = int(sy + idx * 11 * math.sin(angle) + rng.randint(-2, 2))
                draw.ellipse([cx - 5, cy - 5, cx + 5, cy + 5], fill=(186, 132, 174))
                draw.ellipse([cx - 3, cy - 3, cx + 3, cy + 3], fill=(78, 38, 112))

    else:
        # Post-NAT fibrous tumor bed with pale hyalinized stroma and scattered residual clusters
        for _ in range(25):
            x0 = rng.randint(0, w)
            y0 = rng.randint(0, h)
            r = rng.randint(24, 60)
            draw.ellipse([x0 - r, y0 - r, x0 + r, y0 + r], fill=(245, 224, 232))
        for _ in range(7):
            cx = rng.randint(60, w - 60)
            cy = rng.randint(60, h - 60)
            for _ in range(rng.randint(6, 12)):
                nx = cx + rng.randint(-22, 22)
                ny = cy + rng.randint(-18, 18)
                draw.ellipse([nx - 5, ny - 5, nx + 5, ny + 5], fill=(164, 110, 156))
                draw.ellipse([nx - 3, ny - 3, nx + 3, ny + 3], fill=(74, 34, 108))

    img = img.filter(ImageFilter.SMOOTH)
    return _encode_png_data_url(img)


def _make_ihc_image(seed: int, pattern: str = "her2_3plus", size: tuple[int, int] = (560, 400)) -> str:
    """Generate a synthetic DAB-brown / hematoxylin-blue IHC placeholder PNG."""
    rng = random.Random(seed)
    w, h = size
    # Pale blue-gray hematoxylin counterstain background
    img = Image.new("RGB", (w, h), (232, 238, 245))
    draw = ImageDraw.Draw(img)

    # Subtle stromal counterstain waves
    for _ in range(28):
        y0 = rng.randint(0, h)
        y1 = y0 + rng.randint(-30, 30)
        draw.line([(0, y0), (w, y1)], fill=(220, 228, 238), width=rng.randint(8, 18))

    if pattern == "her2_1plus":
        # Faint, barely perceptible incomplete membranous brown staining
        for _ in range(24):
            cx = rng.randint(35, w - 35)
            cy = rng.randint(35, h - 35)
            r = rng.randint(14, 26)
            draw.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(214, 224, 236))
            draw.arc(
                [cx - r, cy - r, cx + r, cy + r],
                start=rng.randint(0, 180),
                end=rng.randint(200, 310),
                fill=(176, 132, 92),
                width=2,
            )
            draw.ellipse([cx - 5, cy - 5, cx + 5, cy + 5], fill=(118, 138, 174))

    elif pattern == "her2_3plus":
        # Strong complete circumferential ("chicken-wire") membranous DAB brown staining
        for _ in range(38):
            cx = rng.randint(30, w - 30)
            cy = rng.randint(30, h - 30)
            r = rng.randint(14, 24)
            draw.ellipse(
                [cx - r, cy - r, cx + r, cy + r],
                fill=(226, 214, 200),
                outline=(118, 58, 18),
                width=4,
            )
            draw.ellipse([cx - 5, cy - 5, cx + 5, cy + 5], fill=(104, 126, 166))

    elif pattern == "er_positive":
        # Strong diffuse nuclear DAB brown staining
        for _ in range(95):
            cx = rng.randint(20, w - 20)
            cy = rng.randint(20, h - 20)
            rx = rng.randint(5, 8)
            ry = rng.randint(4, 7)
            brown = rng.choice([(122, 62, 22), (140, 74, 28), (104, 50, 16)])
            draw.ellipse([cx - rx, cy - ry, cx + rx, cy + ry], fill=brown)

    else:
        # E-cadherin loss in invasive lobular cells + intact brown internal control duct
        # Intact normal duct in upper-left as positive internal control
        draw.ellipse([58, 52, 172, 154], fill=(224, 216, 208), outline=(126, 64, 20), width=5)
        draw.ellipse([86, 78, 144, 128], fill=(242, 245, 248), outline=(146, 82, 32), width=3)
        # Negative invasive lobular cords (hematoxylin blue nuclei only, no brown membrane)
        for _ in range(14):
            sx = rng.randint(190, w - 100)
            sy = rng.randint(30, h - 30)
            for idx in range(rng.randint(6, 11)):
                cx = sx + idx * 10
                cy = sy + rng.randint(-3, 3)
                draw.ellipse([cx - 4, cy - 4, cx + 4, cy + 4], fill=(108, 130, 172))

    img = img.filter(ImageFilter.SMOOTH)
    return _encode_png_data_url(img)


@lru_cache(maxsize=1)
def _build_sample_deck() -> dict:
    """Build and cache the de-identified 3-case breast pathology sample DeckRequest dict."""
    deck = DeckRequest(
        conference=ConferenceSettings(
            title="Multidisciplinary Breast Tumor Board",
            institution="Department of Surgical Pathology — Breast Service",
            date="2026-05-14",
            presenter="Breast Pathology Service",
            theme="clinical_navy",
            include_title_slide=True,
        ),
        cases=[
            CaseItem(
                id="sample-case-1",
                case_label="Case 1",
                specimen="Right breast partial mastectomy & sentinel lymph node biopsy",
                clinical_context=(
                    "58F with screening-detected 1.6 cm irregular spiculated mass at right 10 o'clock "
                    "(BI-RADS 5). Prior core needle biopsy showed invasive ductal carcinoma, grade 2."
                ),
                primary_diagnosis="Invasive ductal carcinoma of no special type (NST)",
                nottingham_grade="Grade 2 (Tubules 3, Nuclear Pleomorphism 2, Mitoses 1; Score 6/9)",
                tumor_size="1.7 cm (greatest invasive dimension)",
                dcis="Present, intermediate nuclear grade, cribriform & solid patterns (~15% of tumor volume)",
                lvi="Not identified",
                margins="Negative for invasive carcinoma (closest: posterior 3 mm) and DCIS (closest: superior 4 mm)",
                lymph_nodes="0/2 sentinel lymph nodes positive for metastatic carcinoma (0/2)",
                ptnm_stage="pT1c pN0(sn)",
                prior_biopsy_tx="Prior ultrasound-guided core biopsy (site changes identified); no neoadjuvant therapy",
                biomarkers=BiomarkerProfile(
                    er="Positive (95%, strong nuclear staining)",
                    pr="Positive (80%, moderate-to-strong)",
                    her2="Negative — IHC 1+ (HER2-low)",
                    ki67="14%",
                    additional_ihc="p63/SMMHC confirm invasive component",
                ),
                key_takeaway=(
                    "Early-stage HR+/HER2-low (IHC 1+) node-negative IDC with negative margins; "
                    "candidate for genomic recurrence assay discussion."
                ),
                photos=[
                    PhotomicrographItem(
                        id="sample-c1-p1",
                        filename="case1_he_10x.png",
                        image_data_url=_make_he_image(seed=101, style="ductal"),
                        stain="H&E",
                        magnification="10x",
                        caption="Infiltrating nests and cords of invasive ductal carcinoma in desmoplastic stroma.",
                        fit_mode="contain",
                    ),
                    PhotomicrographItem(
                        id="sample-c1-p2",
                        filename="case1_her2_20x.png",
                        image_data_url=_make_ihc_image(seed=102, pattern="her2_1plus"),
                        stain="HER2 IHC",
                        magnification="20x",
                        caption="Faint, incomplete membranous staining in >10% of tumor cells (IHC 1+, HER2-low).",
                        fit_mode="contain",
                    ),
                ],
            ),
            CaseItem(
                id="sample-case-2",
                case_label="Case 2",
                specimen="Left simple mastectomy & sentinel lymph node biopsy",
                clinical_context=(
                    "66F with subtle architectural distortion on tomosynthesis; breast MRI showed "
                    "3.4 cm non-mass enhancement in left upper outer quadrant."
                ),
                primary_diagnosis="Invasive lobular carcinoma, classic type",
                nottingham_grade="Grade 2 (Tubules 3, Nuclear Pleomorphism 2, Mitoses 1; Score 6/9)",
                tumor_size="3.6 cm (spanning multiple contiguous sections)",
                dcis="LCIS (classic type) present; no DCIS identified",
                lvi="Not identified",
                margins="Negative for invasive carcinoma (closest: deep 5 mm)",
                lymph_nodes="1/3 sentinel lymph nodes positive — isolated macrometastasis (3.2 mm), no ENE",
                ptnm_stage="pT2 pN1a(sn)",
                prior_biopsy_tx="Prior stereotactic core biopsy confirmed ILC; upfront surgical resection",
                biomarkers=BiomarkerProfile(
                    er="Positive (98%, strong)",
                    pr="Positive (70%, moderate)",
                    her2="Negative — IHC 0",
                    ki67="8%",
                    additional_ihc="E-cadherin: Loss of membranous staining in tumor cells (internal ductal control positive)",
                ),
                key_takeaway=(
                    "Classic E-cadherin-negative ILC with single SLN macrometastasis (3.2 mm, no ENE); "
                    "discuss adjuvant endocrine therapy and nodal radiation considerations."
                ),
                photos=[
                    PhotomicrographItem(
                        id="sample-c2-p1",
                        filename="case2_he_20x.png",
                        image_data_url=_make_he_image(seed=201, style="lobular"),
                        stain="H&E",
                        magnification="20x",
                        caption="Classic single-file linear cords of discohesive tumor cells infiltrating fibrous stroma.",
                        fit_mode="contain",
                    ),
                    PhotomicrographItem(
                        id="sample-c2-p2",
                        filename="case2_ecad_20x.png",
                        image_data_url=_make_ihc_image(seed=202, pattern="ecad_loss"),
                        stain="E-cadherin",
                        magnification="20x",
                        caption="Complete loss of membranous staining in invasive lobular cells with intact internal ductal control.",
                        fit_mode="contain",
                    ),
                    PhotomicrographItem(
                        id="sample-c2-p3",
                        filename="case2_er_20x.png",
                        image_data_url=_make_ihc_image(seed=203, pattern="er_positive"),
                        stain="ER IHC",
                        magnification="20x",
                        caption="Strong, diffuse nuclear ER positivity (~98% of invasive tumor nuclei).",
                        fit_mode="contain",
                    ),
                ],
            ),
            CaseItem(
                id="sample-case-3",
                case_label="Case 3",
                specimen="Right partial mastectomy & targeted axillary dissection (post-NAT)",
                clinical_context=(
                    "49F with cT2 cN1 HER2-positive IDC status post 6 cycles TCHP neoadjuvant therapy; "
                    "pre-op MRI showed marked partial radiographic response around biopsy clip."
                ),
                primary_diagnosis="Residual invasive ductal carcinoma with marked treatment effect",
                nottingham_grade="Grade 3 (pre-treatment biopsy; post-NAT cellularity ~10% across 1.8 cm tumor bed)",
                tumor_size="0.8 cm largest contiguous residual focus (tumor bed: 1.8 cm)",
                dcis="Residual high-grade DCIS with central necrosis within tumor bed",
                lvi="Not identified",
                margins="Negative for residual invasive carcinoma (closest: anterior 6 mm) and DCIS (5 mm)",
                lymph_nodes="0/3 lymph nodes positive; clipped node shows fibrosis consistent with treatment response",
                ptnm_stage="ypT1b ypN0",
                prior_biopsy_tx="Status post TCHP x6; biopsy clip and fibrous tumor bed identified",
                biomarkers=BiomarkerProfile(
                    er="Negative (<1%)",
                    pr="Negative (<1%)",
                    her2="Positive — IHC 3+ (pre-NAT & confirmed on residual tumor)",
                    ki67="22% (residual focus)",
                    additional_ihc="RCB Class reported per institutional synoptic template",
                ),
                key_takeaway=(
                    "Node-negative conversion (ypN0) with small residual HER2+ invasive focus (ypT1b); "
                    "discuss adjuvant HER2-directed therapy options."
                ),
                photos=[
                    PhotomicrographItem(
                        id="sample-c3-p1",
                        filename="case3_he_10x.png",
                        image_data_url=_make_he_image(seed=301, style="post_nat"),
                        stain="H&E",
                        magnification="10x",
                        caption="Hyalinized fibrous tumor bed with scattered residual nests of invasive carcinoma.",
                        fit_mode="contain",
                    ),
                    PhotomicrographItem(
                        id="sample-c3-p2",
                        filename="case3_her2_20x.png",
                        image_data_url=_make_ihc_image(seed=302, pattern="her2_3plus"),
                        stain="HER2 IHC",
                        magnification="20x",
                        caption="Strong, complete circumferential membranous staining (IHC 3+) in residual tumor cells.",
                        fit_mode="contain",
                    ),
                ],
            ),
        ],
    )
    return deck.model_dump()


def get_sample_deck() -> dict:
    """Return a fresh copy of the realistic, de-identified 3-case breast pathology sample deck."""
    return copy.deepcopy(_build_sample_deck())

