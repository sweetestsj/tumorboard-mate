"""Pydantic v2 data models for TumorBoard Mate requests and pathology cases.

Note: These models strictly store pathologist-entered text and images.
No clinical scoring, grading, staging, or diagnostic calculations are performed.
"""

from __future__ import annotations

from typing import Literal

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
