"""Clinical color themes for TumorBoard Mate slide generation and UI styling."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, Tuple

RGBTuple = Tuple[int, int, int]


def hex_to_rgb(hex_color: str) -> RGBTuple:
    """Convert a '#RRGGBB' hex string into an (R, G, B) integer tuple."""
    cleaned = hex_color.lstrip("#")
    if len(cleaned) != 6:
        raise ValueError(f"Invalid hex color: {hex_color!r}")
    return (
        int(cleaned[0:2], 16),
        int(cleaned[2:4], 16),
        int(cleaned[4:6], 16),
    )


@dataclass(frozen=True)
class ClinicalTheme:
    """Color palette for a clinical presentation theme."""

    id: str
    name: str
    primary_hex: str
    accent_hex: str
    soft_surface_hex: str
    card_bg_hex: str
    border_hex: str
    text_hex: str
    muted_hex: str
    badge_bg_hex: str

    @property
    def primary_rgb(self) -> RGBTuple:
        return hex_to_rgb(self.primary_hex)

    @property
    def accent_rgb(self) -> RGBTuple:
        return hex_to_rgb(self.accent_hex)

    @property
    def soft_surface_rgb(self) -> RGBTuple:
        return hex_to_rgb(self.soft_surface_hex)

    @property
    def card_bg_rgb(self) -> RGBTuple:
        return hex_to_rgb(self.card_bg_hex)

    @property
    def border_rgb(self) -> RGBTuple:
        return hex_to_rgb(self.border_hex)

    @property
    def text_rgb(self) -> RGBTuple:
        return hex_to_rgb(self.text_hex)

    @property
    def muted_rgb(self) -> RGBTuple:
        return hex_to_rgb(self.muted_hex)

    @property
    def badge_bg_rgb(self) -> RGBTuple:
        return hex_to_rgb(self.badge_bg_hex)

    def to_dict(self) -> dict:
        """Serialize theme metadata and hex colors for API responses."""
        return {
            "id": self.id,
            "name": self.name,
            "primary": self.primary_hex,
            "accent": self.accent_hex,
            "soft_surface": self.soft_surface_hex,
            "card_bg": self.card_bg_hex,
            "border": self.border_hex,
            "text": self.text_hex,
            "muted": self.muted_hex,
            "badge_bg": self.badge_bg_hex,
        }


THEMES: Dict[str, ClinicalTheme] = {
    "clinical_navy": ClinicalTheme(
        id="clinical_navy",
        name="Clinical Navy",
        primary_hex="#1B365D",
        accent_hex="#2B6CB0",
        soft_surface_hex="#F4F7FA",
        card_bg_hex="#FFFFFF",
        border_hex="#D6E0EB",
        text_hex="#1A202C",
        muted_hex="#4A5568",
        badge_bg_hex="#1B365D",
    ),
    "surgical_teal": ClinicalTheme(
        id="surgical_teal",
        name="Surgical Teal",
        primary_hex="#0F4C5C",
        accent_hex="#1B7A8A",
        soft_surface_hex="#F2F8F9",
        card_bg_hex="#FFFFFF",
        border_hex="#CFE2E6",
        text_hex="#1A202C",
        muted_hex="#4A5568",
        badge_bg_hex="#0F4C5C",
    ),
    "academic_burgundy": ClinicalTheme(
        id="academic_burgundy",
        name="Academic Burgundy",
        primary_hex="#6B1D2F",
        accent_hex="#9B2C46",
        soft_surface_hex="#FAF4F5",
        card_bg_hex="#FFFFFF",
        border_hex="#E8D4D8",
        text_hex="#1F1A1C",
        muted_hex="#5A4A4E",
        badge_bg_hex="#6B1D2F",
    ),
    "neutral_slate": ClinicalTheme(
        id="neutral_slate",
        name="Neutral Slate",
        primary_hex="#2D3748",
        accent_hex="#4A5568",
        soft_surface_hex="#F7F8FA",
        card_bg_hex="#FFFFFF",
        border_hex="#CBD5E0",
        text_hex="#1A202C",
        muted_hex="#4A5568",
        badge_bg_hex="#2D3748",
    ),
}

DEFAULT_THEME_ID = "clinical_navy"


def get_theme(name: str | None) -> ClinicalTheme:
    """Return the requested theme, falling back to Clinical Navy if unknown."""
    if not name:
        return THEMES[DEFAULT_THEME_ID]
    return THEMES.get(name.strip().lower(), THEMES[DEFAULT_THEME_ID])
