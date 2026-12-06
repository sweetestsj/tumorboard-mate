"""100% offline deterministic rule-based breast pathology report parser.

Transforms pasted free-text pathology reports, ancillary biomarker profiles,
and coordinator schedule blocks into structured, presentation-ready tumor board
slides matching the client's exact clinical outline format.

No external APIs, no LLMs, no network calls, and no diagnostic calculations.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from typing import Iterable

from app.models import (
    FreeTextCaseItem,
    FreeTextDeckRequest,
    SlideBullet,
    SlidePage,
)

# ---------------------------------------------------------------------------
# Noise / Administrative / PHI line patterns (case-insensitive)
# ---------------------------------------------------------------------------

_NOISE_LINE_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"^\s*requesting\s+provider\s*:", re.IGNORECASE),
    re.compile(r"^\s*radiology\s*:", re.IGNORECASE),
    re.compile(r"^\s*pathology\s+review\s*:", re.IGNORECASE),
    re.compile(r"^\s*site\s*:", re.IGNORECASE),
    re.compile(r"^\s*stage\s*:", re.IGNORECASE),
    re.compile(r"^\s*reason\s+for\s+presentation\s*:", re.IGNORECASE),
    re.compile(r"^\s*path\s+case\s*#\s*:", re.IGNORECASE),
    re.compile(r"^\s*case\s+number\s*,\s*assigned\s+pathologist", re.IGNORECASE),
    re.compile(
        r"^\s*block\s+\d+(?:-\d+)?(?:\s*\([^)]*\))?\s+for\s+(?:cancer|high\s*risk)\s+case",
        re.IGNORECASE,
    ),
    re.compile(r"^\s*block\s+\d+\s+for\s+each\s+case", re.IGNORECASE),
    re.compile(r"^\s*(?:cancer|high\s*risk)\s+case\s*#?\s*\d+\s*:?\s*$", re.IGNORECASE),
    re.compile(r"^\s*results\s*$", re.IGNORECASE),
    re.compile(r"^\s*breast\s+cancer\s+prognostic\s+profile\s*$", re.IGNORECASE),
    re.compile(r"^\s*internal\s+controls\s+are\s+present", re.IGNORECASE),
    re.compile(r"^\s*[-•*]?\s*see\s+synoptic\s+report\b", re.IGNORECASE),
    re.compile(r"^\s*[-•*]?\s*see\s+comment\b", re.IGNORECASE),
    re.compile(r"^\s*[-•*]?\s*prior\s+biopsy\s+site\s+changes\b", re.IGNORECASE),
    re.compile(r"^\s*[-•*]?\s*benign\s+nipple\s+and\s+skin\b", re.IGNORECASE),
    re.compile(r"^\s*[-•*]?\s*benign\s+skin\s*\.?\s*$", re.IGNORECASE),
    re.compile(
        r"^\s*[-•*]?\s*benign\s+breast\s+lobules\s+present\s+in\s+the\s+background\b",
        re.IGNORECASE,
    ),
    re.compile(r"^\s*[-•*]?\s*benign\s+fibroadipose\s+tissue\s*\.?\s*$", re.IGNORECASE),
    re.compile(r"^\s*(?:mrn|medical\s+record(?:\s*(?:no\.?|number|#))?)\s*:", re.IGNORECASE),
    re.compile(r"^\s*(?:dob|date\s+of\s+birth)\s*:", re.IGNORECASE),
    re.compile(r"^\s*patient(?:\s+(?:name|id|dob))?\s*:", re.IGNORECASE),
    re.compile(r"^\s*name\s*:", re.IGNORECASE),
    re.compile(r"^\s*(?:ssn|social\s+security(?:\s*(?:no\.?|number|#))?)\s*:", re.IGNORECASE),
    re.compile(r"^\s*accession(?:\s*(?:#|no\.?|number))?\s*:", re.IGNORECASE),
)

_INLINE_PHI_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(
        r"\b(?:patient\s+name|patient\s+id|mrn|medical\s+record(?:\s*(?:no\.?|number|#))?|"
        r"dob|date\s+of\s+birth|ssn|social\s+security(?:\s*(?:no\.?|number|#))?|"
        r"accession(?:\s*(?:#|no\.?|number))?)\s*:\s*[^|;,\n]+",
        re.IGNORECASE,
    ),
    re.compile(r"\b\d{3}-\d{2}-\d{4}\b"),
)

_POST_BIOPSY_MAMMO_RE = re.compile(
    r"^\s*a\s+post[-\s]?biopsy\s+digital\s+mammogram\b",
    re.IGNORECASE,
)

_NO_INVASIVE_RE = re.compile(
    r"^\s*no\s+invasive\s+carcinoma\s+identified\.?\s*$",
    re.IGNORECASE,
)

_ADDITIONAL_IHC_HEADER_RE = re.compile(r"^\s*additional\s+ihc\s+results\s*:", re.IGNORECASE)
_BLOCK_IHC_LINE_RE = re.compile(
    r"^\s*[A-Z]\d+\s*:\s*.*\b(?:e-?cadherin|ck5/6|p63|smm|er|pr|ae1/ae3)\b",
    re.IGNORECASE,
)

# Date patterns like 8/27/26, 10/14/2026, 09-23-2026
_DATE_RE = re.compile(r"\b(\d{1,2}/\d{1,2}/\d{2,4})\b")
_PURE_DATE_LINE_RE = re.compile(
    r"^\s*(?:date\s*(?:of\s*service)?\s*[:\-]\s*)?(\d{1,2}/\d{1,2}/\d{2,4})(?:\s*\([^)]*\))?\s*$",
    re.IGNORECASE,
)

# Lettered specimen header: "A. Breast, right, 10:00, ...:"
_LETTERED_SPECIMEN_RE = re.compile(r"^\s*([A-Z])\.\s+(.+?):\s*$")

# Unlettered specimen header ending with ":" containing breast/pathology specimen keywords
_SPECIMEN_KEYWORD_RE = re.compile(
    r"\b(?:breast|axilla|axillary|lymph\s+node|sentinel|mastectomy|biopsy|bx|"
    r"excision|resection|margin|flap|mass|nodule|calcifications?|nipple|skin|core)\b",
    re.IGNORECASE,
)

# Sentinel lymph node header & negative count patterns
_SLN_HEADER_RE = re.compile(
    r"^(?P<side>Right|Left)\s+axillary\s+sentinel\s+lymph\s+node\s*#?(?P<num>\d+)\s*,\s*(?P<proc>.+?):?\s*$",
    re.IGNORECASE,
)
_SLN_NEG_RE = re.compile(
    r"negative\s+for\s+carcinoma\s*\(\s*0\s*/\s*(\d+)\s*\)",
    re.IGNORECASE,
)
_SLN_POS_GUARD_RE = re.compile(
    r"\b(?:positive|metasta\w*|isolated\s+tumor\s+cells?|itc|micro-?met\w*|macro-?met\w*|involved\s+by\s+carcinoma)\b"
    r"|\(\s*[1-9]\d*\s*/\s*\d+\s*\)",
    re.IGNORECASE,
)

# Prognostic profile markers
_PROFILE_TRIGGER_RE = re.compile(
    r"(?:breast\s+cancer\s+prognostic\s+profile|"
    r"estrogen\s+receptor\s*\(er\)\s*:|"
    r"progesterone\s+receptor\s*\(pr\)\s*:|"
    r"her-?2\s+by\s+ihc\s*:|"
    r"oncotype(?:\s+dx)?\s*(?:recurrence\s+score|rs))",
    re.IGNORECASE,
)

_BLOCK_REF_RE = re.compile(r"^\s*block\s*:\s*([A-Z])(\d*)(.*)$", re.IGNORECASE | re.MULTILINE)

# Comment / narrative-only block detection
_COMMENT_LABEL_RE = re.compile(r"\bcomment\b", re.IGNORECASE)
_IHC_NARRATIVE_RE = re.compile(
    r"^\s*(?:immunohistochemical\s+stains?|p63\s+immunostain|ae1/ae3|"
    r"the\s+tumor\s+cells\s+of\s+microinvasive|the\s+invasive\s+carcinoma\s+on\s+[A-Z]\d+|"
    r"dcis\s*\([^)]*\)\s+in\s+the\s+background\s+is\s+er)",
    re.IGNORECASE,
)

# Abbreviations (ordered most-specific first)
_ABBREV_RULES: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"(?<!-)\bInvasive\s+ductal\s+carcinoma\b", re.IGNORECASE), "IDC"),
    (re.compile(r"(?<!-)\bInvasive\s+lobular\s+carcinoma\b", re.IGNORECASE), "ILC"),
    (re.compile(r"\bDuctal\s+carcinoma\s+in[\s-]+situ\s*\(DCIS\)", re.IGNORECASE), "DCIS"),
    (re.compile(r"\bLobular\s+carcinoma\s+in[\s-]+situ\s*\(LCIS\)", re.IGNORECASE), "LCIS"),
    (re.compile(r"\batypical\s+ductal\s+hyperplasia\s*\(ADH\)", re.IGNORECASE), "ADH"),
    (re.compile(r"\bflat\s+epithelial\s+atypia\s*\(FEA\)", re.IGNORECASE), "FEA"),
    (re.compile(r"\bflat\s+epithelial\s+atypia\b", re.IGNORECASE), "FEA"),
    (
        re.compile(
            r"\bmeasuring\s+(\d+(?:\.\d+)?\s*(?:mm|cm))\s+in\s+(?:maximum\s+linear\s+dimension|greatest\s+extent)\b",
            re.IGNORECASE,
        ),
        r"size \1",
    ),
    (re.compile(r"\bless\s+than\s+1\s*mm\b", re.IGNORECASE), "<1 mm"),
)

# Pagination budget (estimated visual lines at standard body size)
MAX_VISUAL_LINES_PER_SLIDE = 21.5


# ---------------------------------------------------------------------------
# Internal structures
# ---------------------------------------------------------------------------


@dataclass
class _SpecimenBullet:
    text: str
    level: int = 1


@dataclass
class _ParsedSpecimen:
    letter: str  # "A", "B", ... or ""
    header: str  # without letter prefix, ending with ":"
    bullets: list[_SpecimenBullet] = field(default_factory=list)
    had_raw_findings: bool = False


@dataclass
class _BiomarkerNote:
    block_letter: str  # e.g. "A", "B", "E", or ""
    block_context: str  # e.g. "(Micro-invasive carcinoma, < 1 mm)"
    text: str  # e.g. "ER 90-100% 3+, PR 90-100% 3+, HER2 score 0+, Ki-67 10-20%"


@dataclass
class _Episode:
    date: str = ""
    specimens: list[_ParsedSpecimen] = field(default_factory=list)
    biomarkers: list[_BiomarkerNote] = field(default_factory=list)
    oncotypes: list[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _is_noise_line(line: str) -> bool:
    stripped = line.strip()
    if not stripped:
        return True
    for pat in _NOISE_LINE_PATTERNS:
        if pat.search(stripped):
            return True
    return False


def _strip_inline_phi(text: str) -> str:
    """Remove inline PHI key-value fragments and SSNs from clinical/pathology text."""
    cleaned = text
    for pat in _INLINE_PHI_PATTERNS:
        cleaned = pat.sub("", cleaned)
    # Clean leftover separators from stripped PHI segments
    cleaned = re.sub(r"(?:\s*[|;,]\s*){2,}", "; ", cleaned)
    cleaned = re.sub(r"^\s*[|;,:\-–—]+\s*", "", cleaned)
    cleaned = re.sub(r"\s*[|;,:\-–—]+\s*$", "", cleaned)
    return cleaned.strip()


def _abbreviate_pathology_text(text: str) -> str:
    result = _strip_inline_phi(re.sub(r"\s+", " ", text).strip())
    if not result:
        return ""
    for pat, repl in _ABBREV_RULES:
        result = pat.sub(repl, result)
    # Clean spacing before punctuation
    result = re.sub(r"\s+([,.;:])", r"\1", result)
    result = re.sub(r"\s+", " ", result).strip()
    return result


def _normalize_intensity(raw: str) -> str:
    val = raw.strip()
    if not val:
        return ""
    low = val.lower()
    # Explicit numeric plus score like "3+", "2-3+", "1-2+", "2+"
    m = re.search(r"(\d\s*[-–]\s*\d\+|\d\+)", val)
    if m:
        return re.sub(r"\s+", "", m.group(1)).replace("–", "-")
    if "moderate" in low and "strong" in low:
        return "2-3+"
    if "weak" in low and "moderate" in low:
        return "1-2+"
    if "strong" in low:
        return "3+"
    if "moderate" in low:
        return "2+"
    if "weak" in low:
        return "1+"
    return val


def _extract_receptor_summary(section_text: str, receptor_name: str, full_name: str) -> str:
    """Extract 'ER 90-100% 3+' or 'ER negative' from a prognostic profile block."""
    header_re = re.compile(
        rf"(?:{full_name}\s*\({receptor_name}\)|{full_name}|\b{receptor_name}\b)\s*:\s*([^\n]+)",
        re.IGNORECASE,
    )
    m = header_re.search(section_text)
    if not m:
        return ""

    status_line = m.group(1).strip()
    # Slice the lines following this receptor up to the next receptor / Her2 / Ki67 / blank break
    after = section_text[m.end() :]
    next_marker = re.search(
        r"\n\s*(?:progesterone\s+receptor|estrogen\s+receptor|her-?2|ki-?67|internal\s+controls|additional\s+ihc|block\s*:)",
        after,
        re.IGNORECASE,
    )
    chunk = after[: next_marker.start()] if next_marker else after[:320]

    # Check if negative
    if re.search(r"\bnegative\b", status_line, re.IGNORECASE) and not re.search(
        r"\bpositive\b", status_line, re.IGNORECASE
    ):
        pct_m = re.search(r"(?:positivity|cells)[^:\n]*:\s*([<>]?\s*\d+(?:\s*[-–]\s*\d+)?\s*%)", chunk, re.IGNORECASE)
        if pct_m:
            pct = re.sub(r"\s+", "", pct_m.group(1)).replace("–", "-")
            return f"{receptor_name} negative ({pct})"
        return f"{receptor_name} negative"

    # Extract percentage from status line or subsequent "Tumor cells with nuclear positivity: ..."
    pct = ""
    pct_inline = re.search(r"([<>]?\s*\d+(?:\s*[-–]\s*\d+)?\s*%)", status_line)
    if pct_inline:
        pct = re.sub(r"\s+", "", pct_inline.group(1)).replace("–", "-")
    else:
        pct_m = re.search(
            r"(?:nuclear\s+positivity|positivity|positive\s+cells)[^:\n]*:\s*([<>]?\s*\d+(?:\s*[-–]\s*\d+)?\s*%)",
            chunk,
            re.IGNORECASE,
        )
        if pct_m:
            pct = re.sub(r"\s+", "", pct_m.group(1)).replace("–", "-")

    # Extract intensity
    intensity = ""
    int_m = re.search(r"(?:average\s+)?intensity[^:\n]*:\s*([^\n]+)", chunk, re.IGNORECASE)
    if int_m:
        intensity = _normalize_intensity(int_m.group(1))
    else:
        int_inline = re.search(r"\b(\d(?:-\d)?\+|strong|moderate|weak)\b", status_line, re.IGNORECASE)
        if int_inline:
            intensity = _normalize_intensity(int_inline.group(1))

    parts = [receptor_name]
    if pct:
        parts.append(pct)
    if intensity:
        parts.append(intensity)
    if len(parts) == 1:
        parts.append("positive" if "pos" in status_line.lower() else status_line)
    return " ".join(parts)


def _extract_her2_summary(section_text: str) -> str:
    """Extract 'HER2 score 0+', 'HER2 score 1+', or 'HER2 score 2+/FISH negative'."""
    m = re.search(r"her-?2(?:\s+by\s+ihc|\s+neu)?\s*:\s*([^\n]+)", section_text, re.IGNORECASE)
    if not m:
        return ""

    status_line = m.group(1).strip()
    after = section_text[m.end() :]
    next_marker = re.search(
        r"\n\s*(?:ki-?67|internal\s+controls|additional\s+ihc|block\s*:|estrogen|progesterone)",
        after,
        re.IGNORECASE,
    )
    chunk = (status_line + "\n" + (after[: next_marker.start()] if next_marker else after[:260]))

    score_m = re.search(r"score\s*:\s*([0-3]\+?)", chunk, re.IGNORECASE)
    if not score_m:
        score_m = re.search(r"\b([0-3]\+)\b", chunk)

    score_str = ""
    if score_m:
        raw_score = score_m.group(1).strip()
        if not raw_score.endswith("+"):
            raw_score += "+"
        score_str = f"HER2 score {raw_score}"
    elif re.search(r"\bnegative\b", status_line, re.IGNORECASE):
        score_str = "HER2 negative"
    elif re.search(r"\bpositive\b", status_line, re.IGNORECASE):
        score_str = "HER2 positive"
    elif re.search(r"\bequivocal\b", status_line, re.IGNORECASE):
        score_str = "HER2 equivocal"

    # Check for FISH / ISH result
    fish_m = re.search(
        r"\b(?:fish|ish)\b[^.\n]{0,30}\b(negative|non-?amplified|not\s+amplified|positive|amplified)\b",
        section_text,
        re.IGNORECASE,
    )
    if fish_m and score_str:
        res = fish_m.group(1).lower()
        fish_label = "FISH negative" if ("neg" in res or "non" in res or "not" in res) else "FISH positive"
        score_str = f"{score_str}/{fish_label}"

    return score_str


def _extract_ki67_summary(section_text: str) -> str:
    m = re.search(r"ki-?67\s*[:=]\s*([<>]?\s*\d+(?:\s*[-–]\s*\d+)?\s*%?)", section_text, re.IGNORECASE)
    if not m:
        return ""
    val = re.sub(r"\s+", "", m.group(1)).replace("–", "-")
    if not val.endswith("%"):
        val += "%"
    return f"Ki-67 {val}"


def _extract_oncotype_scores(text: str) -> list[str]:
    scores: list[str] = []
    for m in re.finditer(
        r"oncotype(?:\s+dx)?\s*(?:recurrence\s+score|rs)?\s*[:=]?\s*(\d+)",
        text,
        re.IGNORECASE,
    ):
        scores.append(f"Oncotype recurrence score: {m.group(1)}")
    return scores


def _extract_prognostic_profiles(text: str) -> list[_BiomarkerNote]:
    """Parse one or more Breast Cancer Prognostic Profile sections into concise biomarker lines."""
    if not _PROFILE_TRIGGER_RE.search(text):
        return []

    # Split if multiple prognostic profiles are pasted into a single block
    chunks = re.split(r"(?i)(?=breast\s+cancer\s+prognostic\s+profile)", text)
    notes: list[_BiomarkerNote] = []

    for chunk in chunks:
        if not chunk.strip():
            continue
        er = _extract_receptor_summary(chunk, "ER", "Estrogen Receptor")
        pr = _extract_receptor_summary(chunk, "PR", "Progesterone Receptor")
        her2 = _extract_her2_summary(chunk)
        ki67 = _extract_ki67_summary(chunk)

        parts = [p for p in (er, pr, her2, ki67) if p]
        if not parts:
            continue

        block_letter = ""
        block_context = ""
        bm = _BLOCK_REF_RE.search(chunk)
        if bm:
            block_letter = bm.group(1).upper()
            block_context = bm.group(3).strip()

        notes.append(
            _BiomarkerNote(
                block_letter=block_letter,
                block_context=block_context,
                text=", ".join(parts),
            )
        )

    return notes


def _extract_block_date(block_date: str, content: str) -> str:
    if block_date and block_date.strip():
        return block_date.strip()
    for line in content.splitlines()[:6]:
        m = _PURE_DATE_LINE_RE.match(line)
        if m:
            return m.group(1)
        m2 = re.search(r"(?:date\s+of\s+service|dos|collected)\s*[:\-]\s*(\d{1,2}/\d{1,2}/\d{2,4})", line, re.IGNORECASE)
        if m2:
            return m2.group(1)
    return ""


def _is_unlettered_specimen_header(line: str) -> bool:
    stripped = line.strip()
    if not stripped.endswith(":"):
        return False
    if stripped.startswith(("-", "•", "*")):
        return False
    if _is_noise_line(stripped):
        return False
    if _ADDITIONAL_IHC_HEADER_RE.match(stripped):
        return False
    if re.match(r"^(?:dx|clinical|history|comment|note|tumor\s*#?\d+|block)\s*:", stripped, re.IGNORECASE):
        return False
    return bool(_SPECIMEN_KEYWORD_RE.search(stripped))


def _looks_like_new_subbullet(line: str, prev_text: str) -> bool:
    """Distinguish a new indented diagnosis line from a wrapped sentence continuation."""
    stripped = line.strip()
    if not stripped:
        return False
    if re.match(r"^Tumor\s*#\s*\d+\s*:", stripped, re.IGNORECASE):
        return True
    # If previous line ended with comma or linking word, this is a wrapped continuation
    prev_clean = prev_text.rstrip()
    if prev_clean.endswith(","):
        return False
    if re.search(r"\b(?:of|from|to|for|with|and|in|the|a|an|at|by|is|are|present)\s*$", prev_clean, re.IGNORECASE):
        return False
    # Lowercase start is almost always a wrapped continuation
    if stripped[0].islower():
        return False
    # Capitalized diagnosis starters on an indented line -> sub-bullet
    if re.match(
        r"^(?:Scattered\s+foci|DCIS\b|Ductal\s+carcinoma|LCIS\b|Lobular\s+carcinoma|"
        r"Micro-?invasive|Invasive\b|IDC\b|ILC\b|ADH\b|FEA\b|Oncotype\b)",
        stripped,
    ):
        return True
    return False


def _parse_specimens_from_text(content: str) -> list[_ParsedSpecimen]:
    """Extract specimen sections and cleaned bullets from a pathology report block."""
    lines = content.splitlines()
    specimens: list[_ParsedSpecimen] = []
    current: _ParsedSpecimen | None = None
    in_additional_ihc = False
    in_prognostic_profile = False

    for raw_line in lines:
        stripped = raw_line.strip()
        if not stripped:
            continue

        if _ADDITIONAL_IHC_HEADER_RE.match(stripped):
            in_additional_ihc = True
            continue
        if in_additional_ihc:
            if _BLOCK_IHC_LINE_RE.match(stripped):
                continue
            # If a new specimen header appears, exit IHC block
            if _LETTERED_SPECIMEN_RE.match(stripped) or _is_unlettered_specimen_header(stripped):
                in_additional_ihc = False
            else:
                continue

        # Detect inline Breast Cancer Prognostic Profile section inside the same block
        if re.match(r"^\s*breast\s+cancer\s+prognostic\s+profile\s*$", stripped, re.IGNORECASE) or (
            re.match(r"^\s*estrogen\s+receptor\s*\(er\)\s*:", stripped, re.IGNORECASE)
        ):
            in_prognostic_profile = True
            continue
        if in_prognostic_profile:
            if _LETTERED_SPECIMEN_RE.match(stripped) or _is_unlettered_specimen_header(stripped):
                in_prognostic_profile = False
            else:
                continue

        if _PURE_DATE_LINE_RE.match(stripped):
            continue

        # Check lettered specimen header first: "A. Breast, right, ...:"
        m_let = _LETTERED_SPECIMEN_RE.match(stripped)
        if m_let:
            letter = m_let.group(1).upper()
            header_body = re.sub(r"\s+", " ", m_let.group(2)).strip()
            current = _ParsedSpecimen(letter=letter, header=f"{header_body}:")
            specimens.append(current)
            continue

        # Check unlettered specimen header
        if _is_unlettered_specimen_header(stripped):
            header_body = re.sub(r"\s+", " ", stripped[:-1]).strip()
            current = _ParsedSpecimen(letter="", header=f"{header_body}:")
            specimens.append(current)
            continue

        if current is None:
            continue

        # Inside a specimen section
        if _is_noise_line(stripped):
            current.had_raw_findings = True
            continue
        if _IHC_NARRATIVE_RE.match(stripped) or _BLOCK_IHC_LINE_RE.match(stripped):
            continue

        current.had_raw_findings = True

        # Bullet line starting with -, •, *
        if stripped[0] in ("-", "•", "*"):
            bullet_body = stripped[1:].strip()
            if not bullet_body or _is_noise_line(bullet_body):
                continue
            current.bullets.append(_SpecimenBullet(text=bullet_body, level=1))
            continue

        # Indented Tumor #1 / sub-diagnosis or wrapped continuation line
        if current.bullets:
            prev = current.bullets[-1]
            if re.match(r"^Tumor\s*#\s*\d+\s*:", stripped, re.IGNORECASE):
                # If previous bullet was just "Two foci of invasive carcinoma", keep Tumor #1 as level 1/2
                current.bullets.append(_SpecimenBullet(text=stripped, level=2))
            elif _looks_like_new_subbullet(raw_line, prev.text):
                sub_level = 2 if prev.level >= 1 else 1
                current.bullets.append(_SpecimenBullet(text=stripped, level=sub_level))
            else:
                prev.text = f"{prev.text.rstrip()} {stripped}"
        else:
            current.bullets.append(_SpecimenBullet(text=stripped, level=1))

    # Post-process bullets inside each specimen
    for spec in specimens:
        cleaned: list[_SpecimenBullet] = []
        for b in spec.bullets:
            text = _abbreviate_pathology_text(b.text)
            if not text or _is_noise_line(text):
                continue
            cleaned.append(_SpecimenBullet(text=text, level=b.level))

        # Drop "No invasive carcinoma identified" when another diagnosis exists in the same specimen
        if len(cleaned) > 1:
            cleaned = [b for b in cleaned if not _NO_INVASIVE_RE.match(b.text)]

        spec.bullets = cleaned

    return specimens


def _extract_purely_negative_sln_count(spec: _ParsedSpecimen) -> int | None:
    """Return negative node count ONLY if the SLN specimen is unambiguously 100% negative."""
    if len(spec.bullets) != 1:
        return None
    text = spec.bullets[0].text
    if _SLN_POS_GUARD_RE.search(text):
        return None
    neg_m = _SLN_NEG_RE.search(text)
    if not neg_m:
        return None
    return int(neg_m.group(1))


def _consolidate_slns(specimens: list[_ParsedSpecimen]) -> list[_ParsedSpecimen]:
    """Consolidate consecutive same-side negative sentinel lymph nodes into one specimen."""
    if len(specimens) < 2:
        return specimens

    consolidated: list[_ParsedSpecimen] = []
    i = 0
    while i < len(specimens):
        spec = specimens[i]
        m = _SLN_HEADER_RE.match(spec.header)
        neg_count = _extract_purely_negative_sln_count(spec) if m else None
        if not m or neg_count is None:
            consolidated.append(spec)
            i += 1
            continue

        side = m.group("side").capitalize()
        first_num = int(m.group("num"))
        last_num = first_num
        proc = m.group("proc").strip().rstrip(":")
        total_nodes = neg_count
        group = [spec]
        j = i + 1

        while j < len(specimens):
            nxt = specimens[j]
            nm = _SLN_HEADER_RE.match(nxt.header)
            if not nm or nm.group("side").capitalize() != side:
                break
            nxt_neg_count = _extract_purely_negative_sln_count(nxt)
            if nxt_neg_count is None:
                break
            last_num = int(nm.group("num"))
            total_nodes += nxt_neg_count
            group.append(nxt)
            j += 1

        if len(group) >= 2:
            merged_header = f"{side} axillary sentinel lymph node #{first_num}-#{last_num}, {proc}:"
            merged_bullet = _SpecimenBullet(
                text=f"{total_nodes} lymph nodes, negative for carcinoma (0/{total_nodes})",
                level=1,
            )
            consolidated.append(
                _ParsedSpecimen(
                    letter=group[0].letter,
                    header=merged_header,
                    bullets=[merged_bullet],
                    had_raw_findings=True,
                )
            )
        else:
            consolidated.append(spec)
        i = j

    return consolidated


def _attach_biomarkers_to_episode(episode: _Episode) -> None:
    """Attach condensed prognostic profile lines beneath the matching specimen's invasive bullet."""
    if not episode.biomarkers and not episode.oncotypes:
        return

    for note in episode.biomarkers:
        target_spec: _ParsedSpecimen | None = None
        if note.block_letter:
            for spec in episode.specimens:
                if spec.letter == note.block_letter:
                    target_spec = spec
                    break

        if target_spec is None and episode.specimens:
            # Fallback to the most recent specimen with invasive carcinoma, or last specimen
            for spec in reversed(episode.specimens):
                if any(
                    re.search(r"\b(?:IDC|ILC|invasive|micro-?invasive|carcinoma)\b", b.text, re.IGNORECASE)
                    for b in spec.bullets
                ):
                    target_spec = spec
                    break
            if target_spec is None:
                target_spec = episode.specimens[-1]

        if target_spec is None:
            continue

        # Find best bullet index inside target_spec
        insert_idx = len(target_spec.bullets)
        prefer_micro = bool(re.search(r"micro-?invasive", note.block_context, re.IGNORECASE))

        if prefer_micro:
            for idx, b in enumerate(target_spec.bullets):
                if re.search(r"micro-?invasive", b.text, re.IGNORECASE):
                    insert_idx = idx + 1
                    break

        if insert_idx == len(target_spec.bullets):
            for idx, b in enumerate(target_spec.bullets):
                if re.search(r"\b(?:IDC|ILC|invasive|micro-?invasive|carcinoma)\b", b.text, re.IGNORECASE) and not re.search(
                    r"\b(?:two\s+foci\s+of\s+invasive|margins?|negative\s+for\s+carcinoma)\b",
                    b.text,
                    re.IGNORECASE,
                ):
                    insert_idx = idx + 1
                    break

        target_spec.bullets.insert(insert_idx, _SpecimenBullet(text=note.text, level=2))

    for onco in episode.oncotypes:
        if episode.specimens:
            # Attach to the first specimen with invasive carcinoma
            target = episode.specimens[-1]
            for spec in episode.specimens:
                if any(re.search(r"\b(?:IDC|ILC|invasive)\b", b.text, re.IGNORECASE) for b in spec.bullets):
                    target = spec
                    break
            target.bullets.append(_SpecimenBullet(text=onco, level=2))


def _estimate_bullet_visual_lines(bullet: SlideBullet) -> float:
    """Estimate how many visual wrapped lines a bullet occupies on a 16:9 summary slide."""
    chars_per_line = 86 if bullet.level == 0 else (80 if bullet.level == 1 else 74)
    text_len = max(1, len(bullet.text))
    lines = max(1, math.ceil(text_len / float(chars_per_line)))
    # Add small vertical rhythm weight for bold/date headers
    if bullet.is_date:
        return lines + 0.45
    if bullet.level == 0 and bullet.bold:
        return lines + 0.25
    return float(lines)


def _format_slide_plain_text(header: str, bullets: list[SlideBullet]) -> str:
    lines: list[str] = []
    if header.strip():
        lines.append(header.strip())
    for b in bullets:
        if b.level <= 0:
            lines.append(b.text)
        elif b.level == 1:
            lines.append(f"  • {b.text}")
        else:
            lines.append(f"    ◦ {b.text}")
    return "\n".join(lines)


def _normalize_header_cmp(text: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[–—\-]+", "-", text.strip())).lower()


def _parse_plain_text_to_bullets(plain_text: str, header: str) -> list[SlideBullet]:
    """Convert user-edited plain_text back into structured SlideBullets."""
    bullets: list[SlideBullet] = []
    raw_lines = plain_text.splitlines()
    norm_header = _normalize_header_cmp(header) if header else ""
    seen_non_empty = False

    for raw in raw_lines:
        if not raw.strip():
            continue
        stripped = raw.strip()
        if not seen_non_empty:
            seen_non_empty = True
            if norm_header and _normalize_header_cmp(stripped) == norm_header:
                continue

        # Detect indent and bullet glyph
        leading_ws = len(raw) - len(raw.lstrip(" \t"))
        expanded_ws = len(raw.replace("\t", "  ")) - len(raw.replace("\t", "  ").lstrip(" "))

        if stripped.startswith("◦") or stripped.startswith("o ") or expanded_ws >= 4:
            text = re.sub(r"^[◦o•\-*]\s*", "", stripped).strip()
            if text:
                bullets.append(SlideBullet(text=text, level=2, bold=False, is_date=False))
        elif stripped.startswith(("•", "-", "*")) or expanded_ws >= 2 or leading_ws >= 1:
            text = re.sub(r"^[•\-*]\s*", "", stripped).strip()
            if text:
                bullets.append(SlideBullet(text=text, level=1, bold=False, is_date=False))
        else:
            is_dt = bool(_PURE_DATE_LINE_RE.match(stripped))
            bullets.append(SlideBullet(text=stripped, level=0, bold=True, is_date=is_dt))

    return bullets


def _append_bullet_stream(
    bullets: list[SlideBullet],
    pages: list[list[SlideBullet]],
    current_page: list[SlideBullet],
    current_lines: float,
) -> tuple[list[SlideBullet], float]:
    """Append an oversized single-specimen bullet list, splitting cleanly across slides."""
    cont_header: SlideBullet | None = None
    for b in bullets:
        if b.level == 0 and not b.is_date:
            base = b.text.rstrip(":").strip()
            if base and not base.lower().endswith("(cont.)"):
                cont_header = SlideBullet(text=f"{base} (cont.):", level=0, bold=True, is_date=False)
            break

    for b in bullets:
        b_lines = _estimate_bullet_visual_lines(b)
        if current_page and (current_lines + b_lines > MAX_VISUAL_LINES_PER_SLIDE):
            pages.append(current_page)
            current_page = []
            current_lines = 0.0
            if cont_header is not None and b.level > 0:
                current_page.append(cont_header)
                current_lines += _estimate_bullet_visual_lines(cont_header)
        current_page.append(b)
        current_lines += b_lines

    return current_page, current_lines


def _paginate_groups(groups: list[list[SlideBullet]]) -> list[list[SlideBullet]]:
    """Split bullet groups across slides so no slide exceeds MAX_VISUAL_LINES_PER_SLIDE."""
    if not groups:
        return []

    pages: list[list[SlideBullet]] = []
    current_page: list[SlideBullet] = []
    current_lines = 0.0

    for group in groups:
        if not group:
            continue
        group_lines = sum(_estimate_bullet_visual_lines(b) for b in group)

        if current_page and (current_lines + group_lines > MAX_VISUAL_LINES_PER_SLIDE):
            pages.append(current_page)
            current_page = []
            current_lines = 0.0

        # If a single group itself exceeds the page budget, split at specimen boundaries inside it
        if group_lines > MAX_VISUAL_LINES_PER_SLIDE and len(group) > 1:
            sub_groups: list[list[SlideBullet]] = []
            cur_sub: list[SlideBullet] = []
            for b in group:
                if b.level == 0 and not b.is_date and cur_sub:
                    # Keep date attached to first specimen if cur_sub only has the date
                    if len(cur_sub) == 1 and cur_sub[0].is_date:
                        cur_sub.append(b)
                    else:
                        sub_groups.append(cur_sub)
                        cur_sub = [b]
                else:
                    cur_sub.append(b)
            if cur_sub:
                sub_groups.append(cur_sub)

            for sg in sub_groups:
                sg_lines = sum(_estimate_bullet_visual_lines(b) for b in sg)
                if current_page and (current_lines + sg_lines > MAX_VISUAL_LINES_PER_SLIDE):
                    pages.append(current_page)
                    current_page = []
                    current_lines = 0.0
                if sg_lines > MAX_VISUAL_LINES_PER_SLIDE and len(sg) > 1:
                    current_page, current_lines = _append_bullet_stream(
                        sg, pages, current_page, current_lines
                    )
                else:
                    current_page.extend(sg)
                    current_lines += sg_lines
        else:
            current_page.extend(group)
            current_lines += group_lines

    if current_page:
        pages.append(current_page)

    return pages


def _build_case_header(case: FreeTextCaseItem) -> str:
    initials = case.initials.strip().upper()
    prefix = f"HIGH RISK CASE {case.case_number}" if case.category == "high_risk" else f"CASE {case.case_number}"
    return f"{prefix} – {initials}" if initials else prefix


def _parse_case_to_slides(case: FreeTextCaseItem) -> list[SlidePage]:
    """Parse a single FreeTextCaseItem into one or more SlidePage objects."""
    header = _build_case_header(case)

    # 1. Respect user-edited slides directly when provided
    if case.edited_slides:
        result_slides: list[SlidePage] = []
        has_photo_slide = False
        for edited in case.edited_slides:
            slide_header = edited.header.strip() or header
            if edited.kind == "case_summary":
                if edited.plain_text.strip():
                    bullets = _parse_plain_text_to_bullets(edited.plain_text, slide_header)
                    plain = _format_slide_plain_text(slide_header, bullets)
                else:
                    bullets = list(edited.bullets)
                    plain = _format_slide_plain_text(slide_header, bullets)
                result_slides.append(
                    SlidePage(
                        kind="case_summary",
                        case_id=case.id,
                        header=slide_header,
                        bullets=bullets,
                        plain_text=plain,
                    )
                )
            elif edited.kind == "case_photos":
                has_photo_slide = True
                photos = list(edited.photos)
                result_slides.append(
                    SlidePage(
                        kind="case_photos",
                        case_id=case.id,
                        header=slide_header,
                        photos=photos,
                        plain_text=(
                            f"{slide_header}\n[Photomicrograph Slide — {len(photos)} image(s)]"
                            if photos
                            else f"{slide_header}\n[Photomicrograph Slide]"
                        ),
                    )
                )

        if not has_photo_slide:
            result_slides.extend(_build_photo_slides(case, header))
        return result_slides

    # 2. Parse text_blocks sequentially into episodes
    episodes: list[_Episode] = []
    current_ep: _Episode | None = None
    dx_fallback_lines: list[str] = []
    fallback_date = ""
    raw_non_noise_fallback: list[str] = []

    for block in case.text_blocks:
        content = (block.content or "").strip()
        label = (block.label or "").strip()
        block_date = _extract_block_date(block.date, content)
        if block_date and not fallback_date:
            fallback_date = block_date

        if not content:
            continue

        # Collect Dx: lines for schedule-only fallback
        for raw_line in content.splitlines():
            m_dx = re.match(r"^\s*dx\s*:\s*(.+)$", raw_line.strip(), re.IGNORECASE)
            if m_dx:
                dx_val = _abbreviate_pathology_text(m_dx.group(1))
                if dx_val:
                    dx_fallback_lines.append(dx_val)

        # Extract oncotype scores from any block
        oncotypes = _extract_oncotype_scores(content)

        # Extract prognostic profiles from any block
        profiles = _extract_prognostic_profiles(content)

        # Check if this is purely a comment block (skip narrative comment text unless it has specimens/profiles)
        is_comment_block = bool(_COMMENT_LABEL_RE.search(label)) and not profiles

        # Parse specimen sections (unless comment block)
        specimens = [] if is_comment_block else _parse_specimens_from_text(content)

        if specimens:
            # Start a new episode when date changes or when no episode exists or current episode already has specimens and a new date or letter A restarts
            start_new = (
                current_ep is None
                or (block_date and current_ep.date and block_date != current_ep.date)
                or (
                    current_ep.specimens
                    and specimens[0].letter == "A"
                    and any(s.letter == "A" for s in current_ep.specimens)
                )
            )
            if start_new:
                current_ep = _Episode(date=block_date)
                episodes.append(current_ep)
            elif block_date and not current_ep.date:
                current_ep.date = block_date

            current_ep.specimens.extend(specimens)
            if profiles:
                current_ep.biomarkers.extend(profiles)
            if oncotypes:
                current_ep.oncotypes.extend(oncotypes)
        elif profiles or oncotypes:
            if current_ep is None:
                current_ep = _Episode(date=block_date)
                episodes.append(current_ep)
            elif block_date and not current_ep.date:
                current_ep.date = block_date
            current_ep.biomarkers.extend(profiles)
            current_ep.oncotypes.extend(oncotypes)
        else:
            # Save non-noise, non-mammo lines as last-resort fallback
            if not is_comment_block:
                for raw_line in content.splitlines():
                    st = raw_line.strip()
                    if (
                        st
                        and not _is_noise_line(st)
                        and not _POST_BIOPSY_MAMMO_RE.match(st)
                        and not _IHC_NARRATIVE_RE.match(st)
                        and not _BLOCK_IHC_LINE_RE.match(st)
                        and not re.match(r"^\s*dx\s*:", st, re.IGNORECASE)
                        and not _PURE_DATE_LINE_RE.match(st)
                    ):
                        raw_non_noise_fallback.append(_abbreviate_pathology_text(st))

    # 3. Clean up each episode: drop benign auxiliary specimens, consolidate SLNs, attach biomarkers
    bullet_groups: list[list[SlideBullet]] = []
    last_emitted_date = ""

    for ep in episodes:
        # Filter out purely benign auxiliary specimens when non-benign specimens exist in this episode
        non_empty_specs = [s for s in ep.specimens if s.bullets]
        if non_empty_specs:
            ep.specimens = non_empty_specs

        # Consolidate consecutive same-side negative sentinel lymph nodes
        ep.specimens = _consolidate_slns(ep.specimens)

        # Attach prognostic profile lines & oncotype scores
        _attach_biomarkers_to_episode(ep)

        ep_bullets: list[SlideBullet] = []
        if ep.date and ep.date != last_emitted_date:
            ep_bullets.append(SlideBullet(text=ep.date, level=0, bold=True, is_date=True))
            last_emitted_date = ep.date

        for spec in ep.specimens:
            ep_bullets.append(SlideBullet(text=spec.header, level=0, bold=True, is_date=False))
            for sb in spec.bullets:
                ep_bullets.append(SlideBullet(text=sb.text, level=sb.level, bold=False, is_date=False))

        # If episode had biomarkers/oncotypes but no specimens at all
        if not ep.specimens and (ep.biomarkers or ep.oncotypes):
            for note in ep.biomarkers:
                ep_bullets.append(SlideBullet(text=note.text, level=1, bold=False, is_date=False))
            for onco in ep.oncotypes:
                ep_bullets.append(SlideBullet(text=onco, level=1, bold=False, is_date=False))

        if ep_bullets:
            bullet_groups.append(ep_bullets)

    # 4. Schedule-Only Fallback if no formal pathology specimens were parsed
    if not bullet_groups:
        fallback_bullets: list[SlideBullet] = []
        if fallback_date:
            fallback_bullets.append(SlideBullet(text=fallback_date, level=0, bold=True, is_date=True))
        if dx_fallback_lines:
            for dx_line in dx_fallback_lines:
                fallback_bullets.append(SlideBullet(text=dx_line, level=1, bold=False, is_date=False))
        elif raw_non_noise_fallback:
            for line in raw_non_noise_fallback:
                fallback_bullets.append(SlideBullet(text=line, level=1, bold=False, is_date=False))
        if fallback_bullets:
            bullet_groups.append(fallback_bullets)

    # 5. Paginate across one or more case_summary slides
    pages = _paginate_groups(bullet_groups)
    slides: list[SlidePage] = []

    if not pages:
        # Always emit at least 1 summary slide for a case
        slides.append(
            SlidePage(
                kind="case_summary",
                case_id=case.id,
                header=header,
                bullets=[],
                plain_text=header,
            )
        )
    else:
        for page_bullets in pages:
            slides.append(
                SlidePage(
                    kind="case_summary",
                    case_id=case.id,
                    header=header,
                    bullets=page_bullets,
                    plain_text=_format_slide_plain_text(header, page_bullets),
                )
            )

    # 6. Append photo slide(s)
    slides.extend(_build_photo_slides(case, header))
    return slides


def _build_photo_slides(case: FreeTextCaseItem, header: str) -> list[SlidePage]:
    slides: list[SlidePage] = []
    if case.photos:
        for idx in range(0, len(case.photos), 4):
            chunk = case.photos[idx : idx + 4]
            slides.append(
                SlidePage(
                    kind="case_photos",
                    case_id=case.id,
                    header=header,
                    photos=chunk,
                    plain_text=f"{header}\n[Photomicrograph Slide — {len(chunk)} image(s)]",
                )
            )
    elif case.include_photo_slide:
        slides.append(
            SlidePage(
                kind="case_photos",
                case_id=case.id,
                header=header,
                photos=[],
                plain_text=f"{header}\n[Photomicrograph Slide]",
            )
        )
    return slides


def build_deck_slides(request: FreeTextDeckRequest) -> list[SlidePage]:
    """Build the complete ordered, sequentially numbered list of SlidePage objects."""
    slides: list[SlidePage] = []
    conf = request.conference

    if conf.include_title_slide:
        title_lines = [
            line.strip()
            for line in (conf.title, conf.subtitle, conf.fellow, conf.attending, conf.date)
            if line and line.strip()
        ]
        slides.append(
            SlidePage(
                kind="title",
                header=conf.title,
                plain_text="\n".join(title_lines),
            )
        )

    for case in request.cases:
        slides.extend(_parse_case_to_slides(case))

    if conf.include_thank_you_slide:
        slides.append(
            SlidePage(
                kind="thank_you",
                header="Thank you",
                plain_text="Thank you",
            )
        )

    for idx, slide in enumerate(slides, start=1):
        slide.slide_number = idx

    return slides


def parse_deck_to_slides(request: FreeTextDeckRequest) -> dict:
    """Parse a FreeTextDeckRequest into JSON-serializable slides and summary metrics.

    Returns:
        {
            "slides": [SlidePage dict...],
            "summary": {
                "cancer_cases": int,
                "high_risk_cases": int,
                "total_slides": int,
            }
        }
    """
    slides = build_deck_slides(request)
    cancer_cases = sum(1 for c in request.cases if c.category == "cancer")
    high_risk_cases = sum(1 for c in request.cases if c.category == "high_risk")

    return {
        "slides": [s.model_dump() for s in slides],
        "summary": {
            "cancer_cases": cancer_cases,
            "high_risk_cases": high_risk_cases,
            "total_slides": len(slides),
        },
    }
