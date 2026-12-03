"""In-memory coordinator schedule importer (.xlsx and .docx) with HIPAA PHI column guard.

Parses tumor board coordinator schedules into de-identified CaseItem structures
without writing any uploaded files to disk. Explicitly detects and skips potential
PHI columns (e.g., Patient Name, MRN, DOB, SSN) for HIPAA safety.
"""

from __future__ import annotations

import io
import re
from pathlib import Path
from typing import Dict, List, Sequence, Tuple

import docx
import openpyxl

from app.models import BiomarkerProfile, CaseItem

SUPPORTED_SCHEDULE_EXTENSIONS = {".xlsx", ".docx"}

# Explicit PHI header patterns (normalized lowercase) that MUST be skipped for HIPAA safety
PHI_HEADERS = {
    "mrn",
    "dob",
    "date of birth",
    "patient",
    "patient name",
    "name",
    "last name",
    "first name",
    "ssn",
    "medical record",
    "medical record number",
    "birth date",
    "birthdate",
    "patient id",
    "full name",
    "social security",
}

# Case-insensitive normalized header -> CaseItem / BiomarkerProfile field mapping
HEADER_MAP: Dict[str, str] = {
    # case_label
    "case": "case_label",
    "case #": "case_label",
    "case no": "case_label",
    "case no.": "case_label",
    "case number": "case_label",
    "case label": "case_label",
    "#": "case_label",
    "no.": "case_label",
    "no": "case_label",
    # specimen
    "specimen": "specimen",
    "procedure": "specimen",
    "site": "specimen",
    "laterality": "specimen",
    "accession site": "specimen",
    "surgery": "specimen",
    # clinical_context
    "clinical": "clinical_context",
    "clinical history": "clinical_context",
    "history": "clinical_context",
    "clinical context": "clinical_context",
    "imaging": "clinical_context",
    "indication": "clinical_context",
    "presentation": "clinical_context",
    # primary_diagnosis
    "diagnosis": "primary_diagnosis",
    "primary diagnosis": "primary_diagnosis",
    "pathology": "primary_diagnosis",
    "path": "primary_diagnosis",
    "dx": "primary_diagnosis",
    "pathologic diagnosis": "primary_diagnosis",
    # nottingham_grade
    "grade": "nottingham_grade",
    "nottingham": "nottingham_grade",
    "nottingham grade": "nottingham_grade",
    "histologic grade": "nottingham_grade",
    # tumor_size
    "size": "tumor_size",
    "tumor size": "tumor_size",
    "invasive size": "tumor_size",
    # dcis
    "dcis": "dcis",
    "in situ": "dcis",
    # lvi
    "lvi": "lvi",
    "lymphovascular": "lvi",
    "lymphovascular invasion": "lvi",
    # margins
    "margin": "margins",
    "margins": "margins",
    "surgical margins": "margins",
    # lymph_nodes
    "nodes": "lymph_nodes",
    "lymph nodes": "lymph_nodes",
    "sln": "lymph_nodes",
    "sentinel": "lymph_nodes",
    "axillary": "lymph_nodes",
    # ptnm_stage
    "stage": "ptnm_stage",
    "ptnm": "ptnm_stage",
    "tnm": "ptnm_stage",
    "pathologic stage": "ptnm_stage",
    # prior_biopsy_tx
    "prior": "prior_biopsy_tx",
    "prior biopsy": "prior_biopsy_tx",
    "treatment": "prior_biopsy_tx",
    "neoadjuvant": "prior_biopsy_tx",
    "nat": "prior_biopsy_tx",
    "prior tx": "prior_biopsy_tx",
    "prior biopsy / tx": "prior_biopsy_tx",
    # biomarkers.er
    "er": "biomarkers.er",
    "estrogen": "biomarkers.er",
    "estrogen receptor": "biomarkers.er",
    # biomarkers.pr
    "pr": "biomarkers.pr",
    "progesterone": "biomarkers.pr",
    "progesterone receptor": "biomarkers.pr",
    # biomarkers.her2
    "her2": "biomarkers.her2",
    "her-2": "biomarkers.her2",
    "her2/neu": "biomarkers.her2",
    "her2 ihc": "biomarkers.her2",
    "her2 ihc / ish": "biomarkers.her2",
    # biomarkers.ki67
    "ki67": "biomarkers.ki67",
    "ki-67": "biomarkers.ki67",
    "mib1": "biomarkers.ki67",
    "mib-1": "biomarkers.ki67",
    # biomarkers.additional_ihc
    "ihc": "biomarkers.additional_ihc",
    "additional ihc": "biomarkers.additional_ihc",
    "stains": "biomarkers.additional_ihc",
    "other ihc": "biomarkers.additional_ihc",
    # key_takeaway
    "takeaway": "key_takeaway",
    "key takeaway": "key_takeaway",
    "discussion": "key_takeaway",
    "question": "key_takeaway",
    "notes": "key_takeaway",
    "comments": "key_takeaway",
}

_CASE_PREFIX_RE = re.compile(
    r"^(?:[-*•]\s*)?(?P<label>case\s*#?\s*\d+[A-Za-z]?)\s*[:\-–—]?\s*(?P<rest>.*)$",
    re.IGNORECASE,
)
_KV_LINE_RE = re.compile(r"^(?:[-*•]\s*)?(?P<key>[A-Za-z0-9#/.\-\s]{1,36}?)\s*:\s*(?P<val>.+)$")


def _normalize_header(raw: object) -> str:
    """Normalize a column header for case-insensitive matching."""
    text = str(raw or "").strip().lower()
    text = re.sub(r"[\r\n\t]+", " ", text)
    text = re.sub(r"\s+", " ", text)
    text = text.rstrip(":* ").strip()
    return text


def _is_phi_header(normalized: str) -> bool:
    """Return True if a normalized header matches a potential HIPAA PHI column."""
    if not normalized:
        return False
    if normalized in PHI_HEADERS:
        return True
    # Catch composite headers like "Patient Full Name", "Patient MRN", "Patient DOB"
    for phi_key in ("mrn", "dob", "date of birth", "patient name", "ssn", "medical record"):
        if phi_key in normalized:
            return True
    return False


def _cell_to_str(val: object) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _set_case_field(case_fields: dict, bio_fields: dict, target: str, value: str) -> None:
    if not value:
        return
    if target.startswith("biomarkers."):
        sub_key = target.split(".", 1)[1]
        if bio_fields.get(sub_key):
            bio_fields[sub_key] = f"{bio_fields[sub_key]}; {value}"
        else:
            bio_fields[sub_key] = value
    else:
        if case_fields.get(target):
            case_fields[target] = f"{case_fields[target]}; {value}"
        else:
            case_fields[target] = value


def _build_case_item(index: int, case_fields: dict, bio_fields: dict) -> CaseItem:
    raw_label = (case_fields.get("case_label") or "").strip()
    if not raw_label:
        label = f"Case {index}"
    elif raw_label.isdigit():
        label = f"Case {raw_label}"
    else:
        label = raw_label

    case_fields["case_label"] = label
    case_fields["id"] = f"import-{index}"
    case_fields["biomarkers"] = BiomarkerProfile(**bio_fields)
    return CaseItem(**case_fields)


def _parse_tabular_rows(
    rows: Sequence[Sequence[object]],
) -> Tuple[List[CaseItem], List[str]]:
    """Parse a 2D table (first non-empty row = headers) into CaseItems + warnings."""
    non_empty_rows = [
        [_cell_to_str(cell) for cell in row]
        for row in rows
        if any(_cell_to_str(cell) for cell in row)
    ]
    if not non_empty_rows:
        return [], ["Schedule table was empty; no cases imported."]

    headers_raw = non_empty_rows[0]
    col_mapping: Dict[int, str] = {}
    skipped_phi: List[str] = []
    unmapped_headers: List[str] = []

    for col_idx, raw_hdr in enumerate(headers_raw):
        norm = _normalize_header(raw_hdr)
        if not norm:
            continue
        if _is_phi_header(norm):
            skipped_phi.append(raw_hdr.strip() or norm)
            continue
        target = HEADER_MAP.get(norm)
        if target:
            col_mapping[col_idx] = target
        else:
            unmapped_headers.append(raw_hdr.strip())

    warnings: List[str] = []
    if skipped_phi:
        warnings.append(
            f"Skipped potential PHI column(s) for HIPAA safety: {', '.join(skipped_phi)}"
        )

    if not col_mapping:
        warnings.append(
            "No recognized pathology schedule columns were found in the header row."
        )
        return [], warnings

    cases: List[CaseItem] = []
    for row in non_empty_rows[1:]:
        case_fields: dict = {}
        bio_fields: dict = {}
        has_any_mapped_value = False

        for col_idx, target in col_mapping.items():
            if col_idx >= len(row):
                continue
            val = row[col_idx].strip()
            if val:
                has_any_mapped_value = True
                _set_case_field(case_fields, bio_fields, target, val)

        if not has_any_mapped_value:
            continue

        cases.append(_build_case_item(len(cases) + 1, case_fields, bio_fields))

    return cases, warnings


def _parse_xlsx_bytes(data: bytes) -> Tuple[List[CaseItem], List[str]]:
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    except Exception as exc:
        raise ValueError(f"Unable to read Excel (.xlsx) file: {exc}") from exc

    try:
        ws = wb.active
        if ws is None:
            raise ValueError("Excel workbook contains no active worksheet.")
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()

    return _parse_tabular_rows(rows)


def _parse_docx_paragraphs(paragraphs: Sequence[str]) -> Tuple[List[CaseItem], List[str]]:
    """Fallback parser for .docx schedules written as bullet/line paragraphs."""
    lines = [p.strip() for p in paragraphs if p and p.strip()]
    if not lines:
        return [], ["Document contained no text or tables; no cases imported."]

    cases: List[CaseItem] = []
    skipped_phi: List[str] = []
    current_case: dict | None = None
    current_bio: dict = {}

    def flush_current() -> None:
        nonlocal current_case, current_bio
        if current_case is not None and (
            any(v for k, v in current_case.items() if k != "case_label")
            or any(current_bio.values())
            or current_case.get("case_label")
        ):
            cases.append(_build_case_item(len(cases) + 1, current_case, current_bio))
        current_case = None
        current_bio = {}

    for line in lines:
        case_match = _CASE_PREFIX_RE.match(line)
        if case_match:
            flush_current()
            label = re.sub(r"\s+", " ", case_match.group("label").strip())
            rest = case_match.group("rest").strip()
            current_case = {"case_label": label}
            current_bio = {}

            if rest:
                # Support inline semicolon or pipe separated key: value or summary text
                segments = [s.strip() for s in re.split(r"[;|]", rest) if s.strip()]
                unmatched_parts: List[str] = []
                for seg in segments:
                    kv = _KV_LINE_RE.match(seg)
                    if kv:
                        norm_k = _normalize_header(kv.group("key"))
                        val = kv.group("val").strip()
                        if _is_phi_header(norm_k):
                            if kv.group("key").strip() not in skipped_phi:
                                skipped_phi.append(kv.group("key").strip())
                            continue
                        target = HEADER_MAP.get(norm_k)
                        if target:
                            _set_case_field(current_case, current_bio, target, val)
                            continue
                    unmatched_parts.append(seg)
                if unmatched_parts:
                    _set_case_field(
                        current_case,
                        current_bio,
                        "primary_diagnosis",
                        "; ".join(unmatched_parts),
                    )
            continue

        # Key: Value line belonging to the current case
        kv = _KV_LINE_RE.match(line)
        if kv and current_case is not None:
            raw_k = kv.group("key").strip()
            norm_k = _normalize_header(raw_k)
            val = kv.group("val").strip()
            if _is_phi_header(norm_k):
                if raw_k not in skipped_phi:
                    skipped_phi.append(raw_k)
                continue
            target = HEADER_MAP.get(norm_k)
            if target:
                _set_case_field(current_case, current_bio, target, val)
                continue

        # Free-form continuation text attached to current case clinical context
        if current_case is not None:
            _set_case_field(current_case, current_bio, "clinical_context", line)

    flush_current()

    warnings: List[str] = []
    if skipped_phi:
        warnings.append(
            f"Skipped potential PHI column(s) for HIPAA safety: {', '.join(skipped_phi)}"
        )
    if not cases:
        warnings.append(
            "No structured cases found. Use a table or 'Case 1: ...' lines in .docx files."
        )
    return cases, warnings


def _parse_docx_bytes(data: bytes) -> Tuple[List[CaseItem], List[str]]:
    try:
        document = docx.Document(io.BytesIO(data))
    except Exception as exc:
        raise ValueError(f"Unable to read Word (.docx) file: {exc}") from exc

    # Prefer tables when present (standard tumor board coordinator schedule format)
    if document.tables:
        all_cases: List[CaseItem] = []
        all_warnings: List[str] = []
        for table in document.tables:
            rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
            t_cases, t_warnings = _parse_tabular_rows(rows)
            for w in t_warnings:
                if w not in all_warnings:
                    all_warnings.append(w)
            for c in t_cases:
                c.id = f"import-{len(all_cases) + 1}"
                if not c.case_label.strip():
                    c.case_label = f"Case {len(all_cases) + 1}"
                all_cases.append(c)
        return all_cases, all_warnings

    paragraphs = [p.text for p in document.paragraphs]
    return _parse_docx_paragraphs(paragraphs)


def parse_schedule_bytes(filename: str, data: bytes) -> dict:
    """Parse an uploaded .xlsx or .docx tumor board schedule in memory.

    Returns:
        dict with keys: cases, imported_count, warnings, source_format.

    Raises:
        ValueError: On unsupported extension, empty payload, or corrupt file.
    """
    if not data:
        raise ValueError("Uploaded schedule file is empty.")

    ext = Path((filename or "").strip()).suffix.lower()
    if ext not in SUPPORTED_SCHEDULE_EXTENSIONS:
        raise ValueError(
            f"Unsupported schedule format '{ext or 'unknown'}'. "
            "Please upload an Excel (.xlsx) or Word (.docx) file."
        )

    if ext == ".xlsx":
        cases, warnings = _parse_xlsx_bytes(data)
        source_format = "xlsx"
    else:
        cases, warnings = _parse_docx_bytes(data)
        source_format = "docx"

    return {
        "cases": [case.model_dump() for case in cases],
        "imported_count": len(cases),
        "warnings": warnings,
        "source_format": source_format,
    }
