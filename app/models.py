"""Pydantic v2 data models for TumorBoard Mate requests and pathology cases.

Note: These models strictly store pathologist-entered text and images.
No clinical scoring, grading, staging, or diagnostic calculations are performed.
"""

from __future__ import annotations

from typing import Literal, Optional

from pydantic import BaseModel, Field


class BiomarkerProfile(BaseModel):
    """Breast pathology biomarker summary fields as entered by the pathologist."""

    er: str = ""
    pr: str = ""
    her2: str = ""
    ki67: str = ""
    additional_ihc: str = ""


class AnnotationItem(BaseModel):
    """Single visual annotation overlaid on a photomicrograph (normalized 0..1 coordinates)."""

    id: str = ""
    type: Literal["arrow", "circle", "text"] = "arrow"
    x1: float = 0.0
    y1: float = 0.0
    x2: float = 0.0
    y2: float = 0.0
    text: str = ""
    color: str = "#FACC15"
    stroke_width: float = 3.0


class PhotomicrographItem(BaseModel):
    """Single photomicrograph image with stain, magnification, caption, and framing mode."""

    id: str = ""
    filename: str = ""
    image_data_url: str = ""
    stain: str = "H&E"
    magnification: str = ""
    caption: str = ""
    fit_mode: Literal["contain", "cover"] = "contain"
    annotations: list[AnnotationItem] = Field(default_factory=list)


class CaseItem(BaseModel):
    """Single de-identified breast pathology case for tumor board presentation."""

    id: str = ""
    case_label: str = "Case 1"
    specimen: str = ""
    clinical_context: str = ""
    primary_diagnosis: str = ""
    nottingham_grade: str = ""
    tumor_size: str = ""
    dcis: str = ""
    lvi: str = ""
    margins: str = ""
    lymph_nodes: str = ""
    ptnm_stage: str = ""
    prior_biopsy_tx: str = ""
    biomarkers: BiomarkerProfile = Field(default_factory=BiomarkerProfile)
    key_takeaway: str = ""
    photos: list[PhotomicrographItem] = Field(default_factory=list)


class ConferenceSettings(BaseModel):
    """Deck-level conference metadata and styling preferences."""

    title: str = "Multidisciplinary Breast Tumor Board"
    institution: str = ""
    date: str = ""
    presenter: str = ""
    theme: str = "clinical_navy"
    include_title_slide: bool = True
    layout_mode: Literal["two_slide", "combined"] = "two_slide"
    header_text: str = ""
    footer_text: str = ""


class DeckRequest(BaseModel):
    """Complete payload for generating a tumor board PowerPoint presentation."""

    conference: ConferenceSettings = Field(default_factory=ConferenceSettings)
    cases: list[CaseItem] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Phase 3: Offline free-text pathology parser & exact client-format deck models
# ---------------------------------------------------------------------------


class TextBlockItem(BaseModel):
    """Single pasted pathology report, ancillary test, or clinical note block."""

    id: str = ""
    label: str = ""
    date: str = ""
    content: str = ""


class SlideBullet(BaseModel):
    """Single formatted bullet line on a tumor board pathology summary slide."""

    text: str
    level: int = 0
    bold: bool = False
    is_date: bool = False


class SlidePage(BaseModel):
    """Structured representation of a single slide in the generated tumor board deck."""

    slide_number: int = 1
    kind: Literal["title", "case_summary", "case_photos", "thank_you"] = "case_summary"
    case_id: str = ""
    header: str = ""
    bullets: list[SlideBullet] = Field(default_factory=list)
    plain_text: str = ""
    photos: list[PhotomicrographItem] = Field(default_factory=list)


class FreeTextCaseItem(BaseModel):
    """Single breast pathology case built from one or more pasted free-text blocks."""

    id: str = ""
    category: Literal["cancer", "high_risk"] = "cancer"
    case_number: int = 1
    initials: str = ""
    include_photo_slide: bool = True
    text_blocks: list[TextBlockItem] = Field(default_factory=list)
    edited_slides: Optional[list[SlidePage]] = None
    photos: list[PhotomicrographItem] = Field(default_factory=list)


class TumorBoardConference(BaseModel):
    """Conference header and slide-inclusion settings for the client-format deck."""

    title: str = "MULTIDISCIPLINARY BREAST CONFERENCE"
    subtitle: str = "PATHOLOGY"
    fellow: str = "Breast Pathology Fellow, MD"
    attending: str = "Breast Pathology Attending, MD"
    date: str = ""
    use_client_template: bool = True
    include_title_slide: bool = True
    include_thank_you_slide: bool = True


class FreeTextDeckRequest(BaseModel):
    """Complete request payload for offline parsing and client-format PPTX export."""

    conference: TumorBoardConference = Field(default_factory=TumorBoardConference)
    cases: list[FreeTextCaseItem] = Field(default_factory=list)

