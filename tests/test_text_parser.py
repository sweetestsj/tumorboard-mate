"""Unit tests for the offline deterministic free-text breast pathology parser."""

from __future__ import annotations

import re

from app.client_sample_data import get_client_sample_deck
from app.models import (
    FreeTextCaseItem,
    FreeTextDeckRequest,
    SlidePage,
    TextBlockItem,
    TumorBoardConference,
)
from app.text_parser import parse_deck_to_slides


def _all_slide_text(slide: dict) -> str:
    bullet_text = "\n".join(b["text"] for b in slide.get("bullets", []))
    return f"{slide.get('header', '')}\n{bullet_text}\n{slide.get('plain_text', '')}"


def test_client_sample_deck_parse_case5_and_high_risk():
    """parse_deck_to_slides() accurately parses Case 5 (EAK) and High-Risk Case 1 (MGH)."""
    sample = FreeTextDeckRequest.model_validate(get_client_sample_deck())
    result = parse_deck_to_slides(sample)

    summary = result["summary"]
    slides = result["slides"]

    assert summary["cancer_cases"] == 2
    assert summary["high_risk_cases"] == 1
    assert summary["total_slides"] == len(slides)
    assert [s["slide_number"] for s in slides] == list(range(1, len(slides) + 1))

    # --- Case 5 (EAK) ---
    case5_summary_slides = [
        s for s in slides if s["case_id"] == "case-cancer-5" and s["kind"] == "case_summary"
    ]
    assert len(case5_summary_slides) >= 2, "Case 5 should paginate cleanly across multiple slides"
    assert all(s["header"] == "CASE 5 – EAK" for s in case5_summary_slides)

    case5_all_bullets = [b["text"] for s in case5_summary_slides for b in s["bullets"]]
    case5_joined = "\n".join(case5_all_bullets)

    # Consolidated right SLNs #1-#4 (0/10) and left SLNs #1-#4 (0/6)
    assert any(
        "Right axillary sentinel lymph node #1-#4" in b for b in case5_all_bullets
    ), f"Missing consolidated right SLN header in: {case5_all_bullets}"
    assert any(
        "10 lymph nodes, negative for carcinoma (0/10)" in b for b in case5_all_bullets
    ), f"Missing consolidated right SLN count (0/10) in: {case5_all_bullets}"
    assert any(
        "Left axillary sentinel lymph node #1-#4" in b for b in case5_all_bullets
    ), f"Missing consolidated left SLN header in: {case5_all_bullets}"
    assert any(
        "6 lymph nodes, negative for carcinoma (0/6)" in b for b in case5_all_bullets
    ), f"Missing consolidated left SLN count (0/6) in: {case5_all_bullets}"

    # All 3 condensed Breast Cancer Prognostic Profile lines attached
    profile_bullets = [
        b for b in case5_all_bullets if "ER " in b and "PR " in b and "HER2" in b
    ]
    assert len(profile_bullets) == 3, f"Expected 3 prognostic profile lines, got {profile_bullets}"
    assert any("90-100%" in b and "Ki-67 10-20%" in b for b in profile_bullets)
    assert any(">95%" in b and "70%" in b and "Ki-67 5-10%" in b for b in profile_bullets)
    assert any("90%" in b and "95%" in b and "HER2 score 1+" in b for b in profile_bullets)

    # Purely benign auxiliary specimens (G: benign skin, M: benign fibroadipose tissue) dropped
    assert "skin anterior lateral margin" not in case5_joined.lower()
    assert "new anterior margin superior flap" not in case5_joined.lower()
    assert "benign fibroadipose tissue" not in case5_joined.lower()

    # Micro-invasive / Microinvasive preserved (never corrupted to Micro-IDC)
    assert "Microinvasive carcinoma" in case5_joined
    assert "Micro-invasive ductal carcinoma" in case5_joined
    assert "Micro-IDC" not in case5_joined

    # --- High-Risk Case 1 (MGH) ---
    hr1_summary_slides = [
        s for s in slides if s["case_id"] == "case-highrisk-1" and s["kind"] == "case_summary"
    ]
    hr1_photo_slides = [
        s for s in slides if s["case_id"] == "case-highrisk-1" and s["kind"] == "case_photos"
    ]
    assert len(hr1_summary_slides) == 1
    assert hr1_summary_slides[0]["header"] == "HIGH RISK CASE 1 – MGH"
    assert hr1_photo_slides == [], "High-Risk Case 1 has include_photo_slide=False"

    hr1_text = _all_slide_text(hr1_summary_slides[0])
    assert "ADH" in hr1_text
    assert "FEA" in hr1_text
    assert "calcifications" in hr1_text.lower()
    assert "post biopsy digital mammogram" not in hr1_text.lower()
    assert "satisfactory position" not in hr1_text.lower()


def test_clinical_safety_mixed_positive_and_negative_slns_never_merged():
    """Positive metastatic SLN must be preserved and NEVER merged into a negative node count."""
    # Test both abbreviated "SLN #1" phrasing and full "sentinel lymph node #1, excision" phrasing
    case_abbrev = FreeTextCaseItem(
        id="sln-safety-abbrev",
        category="cancer",
        case_number=1,
        initials="CS",
        include_photo_slide=False,
        text_blocks=[
            TextBlockItem(
                id="b1",
                date="10/20/26",
                content=(
                    "A. Right axillary SLN #1:\n"
                    "-One lymph node positive for metastatic carcinoma (1/1); second node negative (0/1)\n\n"
                    "B. Right axillary SLN #2:\n"
                    "-Two lymph nodes, negative for carcinoma (0/2)\n"
                ),
            )
        ],
    )
    case_full = FreeTextCaseItem(
        id="sln-safety-full",
        category="cancer",
        case_number=2,
        initials="CF",
        include_photo_slide=False,
        text_blocks=[
            TextBlockItem(
                id="b2",
                date="10/20/26",
                content=(
                    "A. Right axillary sentinel lymph node #1, excision:\n"
                    "-One lymph node positive for metastatic carcinoma (1/1); second node negative (0/1)\n\n"
                    "B. Right axillary sentinel lymph node #2, excision:\n"
                    "-Two lymph nodes, negative for carcinoma (0/2)\n\n"
                    "C. Right axillary sentinel lymph node #3, excision:\n"
                    "-Two lymph nodes, negative for carcinoma (0/2)\n"
                ),
            )
        ],
    )

    deck = FreeTextDeckRequest(
        conference=TumorBoardConference(
            include_title_slide=False,
            include_thank_you_slide=False,
        ),
        cases=[case_abbrev, case_full],
    )
    result = parse_deck_to_slides(deck)

    for case_id in ("sln-safety-abbrev", "sln-safety-full"):
        case_slides = [
            s for s in result["slides"] if s["case_id"] == case_id and s["kind"] == "case_summary"
        ]
        assert len(case_slides) == 1
        joined = "\n".join(b["text"] for b in case_slides[0]["bullets"])
        assert "positive for metastatic carcinoma (1/1)" in joined
        # Must NOT have merged the positive node into a negative count
        assert "(0/3)" not in joined
        assert "(0/4)" not in joined or case_id == "sln-safety-full"
        assert "(0/5)" not in joined
        assert "#1-#2" not in joined
        assert "#1-#3" not in joined

    # In case_full, purely negative SLNs #2 and #3 should still consolidate to #2-#3 (0/4)
    full_slide = next(s for s in result["slides"] if s["case_id"] == "sln-safety-full")
    full_joined = "\n".join(b["text"] for b in full_slide["bullets"])
    assert "Right axillary sentinel lymph node #2-#3" in full_joined
    assert "4 lymph nodes, negative for carcinoma (0/4)" in full_joined


def test_hipaa_phi_stripping_in_pathology_and_dx_blocks():
    """Fake PHI in pathology blocks and Dx: clinical blocks is stripped from bullets and plain_text."""
    phi_tokens = (
        "Jane Doe",
        "9876543",
        "04/15/1972",
        "123-45-6789",
        "S26-12345",
    )

    case_path = FreeTextCaseItem(
        id="phi-path",
        category="cancer",
        case_number=1,
        initials="JD",
        include_photo_slide=False,
        text_blocks=[
            TextBlockItem(
                id="p1",
                date="10/21/26",
                content=(
                    "Patient Name: Jane Doe\n"
                    "MRN: 9876543\n"
                    "DOB: 04/15/1972\n"
                    "SSN: 123-45-6789\n"
                    "Accession #: S26-12345\n"
                    "A. Breast, left, 2:00, core biopsy:\n"
                    "- Invasive ductal carcinoma, Nottingham grade 2; Patient Name: Jane Doe; MRN: 9876543; DOB: 04/15/1972; SSN: 123-45-6789; Accession #: S26-12345\n"
                ),
            )
        ],
    )
    case_dx = FreeTextCaseItem(
        id="phi-dx",
        category="cancer",
        case_number=2,
        initials="JD",
        include_photo_slide=False,
        text_blocks=[
            TextBlockItem(
                id="p2",
                date="",
                content=(
                    "Patient Name: Jane Doe\n"
                    "MRN: 9876543\n"
                    "DOB: 04/15/1972\n"
                    "SSN: 123-45-6789\n"
                    "Accession #: S26-12345\n"
                    "Dx: 54F with left breast grade 2 IDC, Patient Name: Jane Doe, MRN: 9876543, DOB: 04/15/1972, SSN: 123-45-6789, Accession #: S26-12345.\n"
                ),
            )
        ],
    )

    deck = FreeTextDeckRequest(
        conference=TumorBoardConference(
            include_title_slide=False,
            include_thank_you_slide=False,
        ),
        cases=[case_path, case_dx],
    )
    result = parse_deck_to_slides(deck)

    for slide in result["slides"]:
        combined = _all_slide_text(slide)
        for token in phi_tokens:
            assert token not in combined, f"PHI leak detected: '{token}' in {combined}"
        # Clinical finding itself must still be preserved
        assert "IDC" in combined
        assert "grade 2" in combined.lower()


def test_edited_slides_round_trip_preserves_edits_without_duplicate_header():
    """User-edited plain_text with leading blank line and hyphen header does not duplicate header."""
    edited_plain = (
        "\n"
        "CASE 1 - ES\n"
        "10/15/26\n"
        "Left breast lumpectomy:\n"
        "  • Custom pathologist note: IDC grade 2, 1.2 cm\n"
        "    ◦ ER 95% 3+, PR 90% 3+, HER2 0+\n"
        "  • Margins widely negative (>5 mm)\n"
    )

    case = FreeTextCaseItem(
        id="edited-1",
        category="cancer",
        case_number=1,
        initials="ES",
        include_photo_slide=False,
        edited_slides=[
            SlidePage(
                kind="case_summary",
                case_id="edited-1",
                header="CASE 1 – ES",
                plain_text=edited_plain,
            )
        ],
    )
    deck = FreeTextDeckRequest(
        conference=TumorBoardConference(
            include_title_slide=False,
            include_thank_you_slide=False,
        ),
        cases=[case],
    )
    result = parse_deck_to_slides(deck)
    assert len(result["slides"]) == 1

    slide = result["slides"][0]
    assert slide["header"] == "CASE 1 – ES"
    bullet_texts = [b["text"] for b in slide["bullets"]]

    # Header must NOT be duplicated as a body bullet
    assert not any(re.match(r"^CASE\s+1\s*[-–—]\s*ES$", t, re.IGNORECASE) for t in bullet_texts)

    # User edits preserved with proper levels and date flag
    assert slide["bullets"][0]["text"] == "10/15/26"
    assert slide["bullets"][0]["is_date"] is True
    assert slide["bullets"][1]["text"] == "Left breast lumpectomy:"
    assert slide["bullets"][1]["level"] == 0
    assert slide["bullets"][2]["text"] == "Custom pathologist note: IDC grade 2, 1.2 cm"
    assert slide["bullets"][2]["level"] == 1
    assert slide["bullets"][3]["text"] == "ER 95% 3+, PR 90% 3+, HER2 0+"
    assert slide["bullets"][3]["level"] == 2
    assert slide["bullets"][4]["text"] == "Margins widely negative (>5 mm)"
    assert slide["bullets"][4]["level"] == 1
    assert "Custom pathologist note: IDC grade 2, 1.2 cm" in slide["plain_text"]


def test_oversized_single_specimen_auto_pagination_with_cont():
    """A single specimen with 50 bullets splits cleanly across multiple slides with '(cont.):'."""
    bullet_lines = "\n".join(
        f"- Histologic finding #{i:02d}: focal ductal proliferation at site {i}"
        for i in range(1, 51)
    )
    case = FreeTextCaseItem(
        id="oversized-1",
        category="cancer",
        case_number=9,
        initials="OV",
        include_photo_slide=False,
        text_blocks=[
            TextBlockItem(
                id="big-1",
                date="11/01/26",
                content=f"A. Right breast, total mastectomy:\n{bullet_lines}\n",
            )
        ],
    )
    deck = FreeTextDeckRequest(
        conference=TumorBoardConference(
            include_title_slide=False,
            include_thank_you_slide=False,
        ),
        cases=[case],
    )
    result = parse_deck_to_slides(deck)
    summary_slides = [s for s in result["slides"] if s["kind"] == "case_summary"]

    assert len(summary_slides) >= 3, f"Expected >=3 paginated slides, got {len(summary_slides)}"
    # Every continuation slide after the first should begin with a '(cont.):' header
    for cont_slide in summary_slides[1:]:
        assert any(
            "(cont.):" in b["text"] and b["level"] == 0 for b in cont_slide["bullets"]
        ), f"Missing '(cont.):' continuation header on slide {cont_slide['slide_number']}"

    # All 50 findings preserved across slides
    all_text = "\n".join(b["text"] for s in summary_slides for b in s["bullets"])
    for i in range(1, 51):
        assert f"Histologic finding #{i:02d}:" in all_text


def test_empty_and_whitespace_only_cases_do_not_crash():
    """Cases with 0 blocks or whitespace-only blocks produce valid slide structures safely."""
    deck = FreeTextDeckRequest(
        conference=TumorBoardConference(
            include_title_slide=True,
            include_thank_you_slide=True,
        ),
        cases=[
            FreeTextCaseItem(
                id="empty-0",
                category="cancer",
                case_number=1,
                initials="EM",
                include_photo_slide=False,
                text_blocks=[],
            ),
            FreeTextCaseItem(
                id="ws-only",
                category="high_risk",
                case_number=1,
                initials="WS",
                include_photo_slide=False,
                text_blocks=[
                    TextBlockItem(id="w1", label="Blank", date="   ", content="   \n\t\n  "),
                ],
            ),
        ],
    )
    result = parse_deck_to_slides(deck)
    slides = result["slides"]

    # Title + 2 case summaries + Thank you = 4 slides
    assert len(slides) == 4
    assert result["summary"] == {
        "cancer_cases": 1,
        "high_risk_cases": 1,
        "total_slides": 4,
    }
    assert slides[0]["kind"] == "title"
    assert slides[1]["kind"] == "case_summary"
    assert slides[1]["header"] == "CASE 1 – EM"
    assert slides[1]["bullets"] == []
    assert slides[2]["kind"] == "case_summary"
    assert slides[2]["header"] == "HIGH RISK CASE 1 – WS"
    assert slides[2]["bullets"] == []
    assert slides[3]["kind"] == "thank_you"
