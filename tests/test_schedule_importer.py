"""Unit and API tests for TumorBoard Mate's coordinator schedule importer (.xlsx / .docx)."""

from __future__ import annotations

import io
import json

import docx
import openpyxl
import pytest
from fastapi.testclient import TestClient

from app.main import app
from app.schedule_importer import parse_schedule_bytes

client = TestClient(app)


# ---------------------------------------------------------------------------
# In-memory test document builders
# ---------------------------------------------------------------------------


def _make_sample_xlsx_bytes() -> bytes:
    """Build an in-memory .xlsx workbook with PHI columns, 2 cases, and 1 blank row."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(
        [
            "Patient Name",
            "MRN",
            "DOB",
            "Case #",
            "Specimen",
            "Primary Diagnosis",
            "Nottingham Grade",
            "ER",
            "PR",
            "HER2",
            "Ki-67",
            "Discussion",
        ]
    )
    ws.append(
        [
            "Jane Doe",
            "MRN-99999",
            "1970-01-01",
            "1",
            "Right breast lumpectomy + SLNB",
            "Invasive ductal carcinoma, NST",
            "Grade 2 (score 6/9)",
            "Positive (95%, strong)",
            "Positive (80%, moderate)",
            "Negative (IHC 1+, HER2-low)",
            "15%",
            "Confirm adjuvant endocrine therapy plan.",
        ]
    )
    # Blank row between cases
    ws.append([None] * 12)
    ws.append(
        [
            "Mary Smith",
            "MRN-88888",
            "1964-05-12",
            "Case 2",
            "Left breast mastectomy",
            "Invasive lobular carcinoma, classic type",
            "Grade 2 (score 6/9)",
            "Positive (90%, strong)",
            "Negative (0%)",
            "Negative (IHC 0)",
            "10%",
            "Review margin clearance and post-mastectomy RT.",
        ]
    )

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _make_sample_docx_table_bytes() -> bytes:
    """Build an in-memory .docx with a schedule table containing a PHI column."""
    doc = docx.Document()
    doc.add_heading("Breast Tumor Board Schedule", level=1)

    headers = [
        "Patient Name",
        "MRN",
        "Case #",
        "Specimen",
        "Primary Diagnosis",
        "ER",
        "PR",
        "HER2",
        "Discussion",
    ]
    rows_data = [
        [
            "Alice Johnson",
            "MRN-12345",
            "1",
            "Left breast core needle biopsy",
            "High-grade DCIS with comedonecrosis",
            "Positive (85%)",
            "Positive (60%)",
            "Not performed",
            "Discuss excision vs mastectomy.",
        ],
        [
            "Barbara Lee",
            "MRN-54321",
            "Case 2B",
            "Right breast partial mastectomy",
            "Invasive mucinous carcinoma",
            "Positive (99%)",
            "Positive (90%)",
            "Negative (IHC 0)",
            "Confirm systemic therapy omission.",
        ],
    ]

    table = doc.add_table(rows=1 + len(rows_data), cols=len(headers))
    for col_idx, h in enumerate(headers):
        table.cell(0, col_idx).text = h
    for row_idx, rdata in enumerate(rows_data, start=1):
        for col_idx, val in enumerate(rdata):
            table.cell(row_idx, col_idx).text = val

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _make_sample_docx_paragraph_bytes() -> bytes:
    """Build an in-memory .docx with no tables, using structured Case 1: / Case 2: paragraphs."""
    doc = docx.Document()
    doc.add_paragraph("Weekly Multidisciplinary Breast Conference")
    doc.add_paragraph("Case 1: Invasive ductal carcinoma, Grade 3")
    doc.add_paragraph("Patient Name: Secret Patient")
    doc.add_paragraph("Specimen: Left breast lumpectomy")
    doc.add_paragraph("ER: Negative (0%)")
    doc.add_paragraph("PR: Negative (0%)")
    doc.add_paragraph("HER2: Positive (IHC 3+)")
    doc.add_paragraph("Discussion: Review neoadjuvant anti-HER2 response.")
    doc.add_paragraph("Case 2: Specimen: Right breast excisional biopsy; Primary Diagnosis: Atypical ductal hyperplasia")
    doc.add_paragraph("Notes: Assess need for surgical re-excision.")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# .xlsx Import (Unit + API) & HIPAA PHI Guard
# ---------------------------------------------------------------------------


def _assert_xlsx_result(result: dict) -> None:
    assert result["imported_count"] == 2
    assert result["source_format"] == "xlsx"
    assert len(result["cases"]) == 2

    c1, c2 = result["cases"]
    assert c1["case_label"] == "Case 1"
    assert c1["specimen"] == "Right breast lumpectomy + SLNB"
    assert c1["primary_diagnosis"] == "Invasive ductal carcinoma, NST"
    assert c1["nottingham_grade"] == "Grade 2 (score 6/9)"
    assert c1["biomarkers"]["er"] == "Positive (95%, strong)"
    assert c1["biomarkers"]["pr"] == "Positive (80%, moderate)"
    assert c1["biomarkers"]["her2"] == "Negative (IHC 1+, HER2-low)"
    assert c1["biomarkers"]["ki67"] == "15%"
    assert c1["key_takeaway"] == "Confirm adjuvant endocrine therapy plan."

    assert c2["case_label"] == "Case 2"
    assert c2["specimen"] == "Left breast mastectomy"
    assert c2["primary_diagnosis"] == "Invasive lobular carcinoma, classic type"
    assert c2["biomarkers"]["er"] == "Positive (90%, strong)"
    assert c2["biomarkers"]["pr"] == "Negative (0%)"
    assert c2["biomarkers"]["her2"] == "Negative (IHC 0)"
    assert c2["biomarkers"]["ki67"] == "10%"
    assert c2["key_takeaway"] == "Review margin clearance and post-mastectomy RT."

    # HIPAA PHI Guard: warnings must report skipped PHI columns
    warnings_joined = " ".join(result["warnings"]).lower()
    assert "phi" in warnings_joined
    assert "patient name" in warnings_joined
    assert "mrn" in warnings_joined
    assert "dob" in warnings_joined

    # HIPAA PHI Guard: zero PHI values anywhere in serialized cases JSON
    cases_json = json.dumps(result["cases"])
    for phi_val in ("Jane Doe", "Mary Smith", "MRN-99999", "MRN-88888", "1970-01-01", "1964-05-12"):
        assert phi_val not in cases_json


def test_xlsx_schedule_import_unit():
    """parse_schedule_bytes accurately parses .xlsx rows, skips blank rows, and strips PHI."""
    xlsx_bytes = _make_sample_xlsx_bytes()
    result = parse_schedule_bytes("breast_schedule.xlsx", xlsx_bytes)
    _assert_xlsx_result(result)


def test_xlsx_schedule_import_api():
    """POST /api/import-schedule parses .xlsx uploads in memory with HIPAA PHI filtering."""
    xlsx_bytes = _make_sample_xlsx_bytes()
    resp = client.post(
        "/api/import-schedule",
        files={
            "file": (
                "breast_schedule.xlsx",
                xlsx_bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        },
    )
    assert resp.status_code == 200
    assert resp.headers.get("cache-control") == "no-store"
    _assert_xlsx_result(resp.json())


# ---------------------------------------------------------------------------
# .docx Table Import (Unit + API)
# ---------------------------------------------------------------------------


def _assert_docx_table_result(result: dict) -> None:
    assert result["imported_count"] == 2
    assert result["source_format"] == "docx"
    assert len(result["cases"]) == 2

    c1, c2 = result["cases"]
    assert c1["case_label"] == "Case 1"
    assert c1["specimen"] == "Left breast core needle biopsy"
    assert c1["primary_diagnosis"] == "High-grade DCIS with comedonecrosis"
    assert c1["biomarkers"]["er"] == "Positive (85%)"
    assert c1["biomarkers"]["pr"] == "Positive (60%)"
    assert c1["biomarkers"]["her2"] == "Not performed"
    assert c1["key_takeaway"] == "Discuss excision vs mastectomy."

    assert c2["case_label"] == "Case 2B"
    assert c2["specimen"] == "Right breast partial mastectomy"
    assert c2["primary_diagnosis"] == "Invasive mucinous carcinoma"
    assert c2["biomarkers"]["er"] == "Positive (99%)"
    assert c2["key_takeaway"] == "Confirm systemic therapy omission."

    warnings_joined = " ".join(result["warnings"]).lower()
    assert "phi" in warnings_joined
    assert "patient name" in warnings_joined

    cases_json = json.dumps(result["cases"])
    for phi_val in ("Alice Johnson", "Barbara Lee", "MRN-12345", "MRN-54321"):
        assert phi_val not in cases_json


def test_docx_table_schedule_import_unit():
    """parse_schedule_bytes parses .docx tables and filters PHI columns."""
    docx_bytes = _make_sample_docx_table_bytes()
    result = parse_schedule_bytes("coordinator_schedule.docx", docx_bytes)
    _assert_docx_table_result(result)


def test_docx_table_schedule_import_api():
    """POST /api/import-schedule parses .docx table uploads and filters PHI columns."""
    docx_bytes = _make_sample_docx_table_bytes()
    resp = client.post(
        "/api/import-schedule",
        files={
            "file": (
                "coordinator_schedule.docx",
                docx_bytes,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        },
    )
    assert resp.status_code == 200
    _assert_docx_table_result(resp.json())


# ---------------------------------------------------------------------------
# .docx Paragraph Fallback Import
# ---------------------------------------------------------------------------


def test_docx_paragraph_fallback_import():
    """parse_schedule_bytes falls back cleanly to structured Case 1:/Case 2: paragraphs."""
    docx_bytes = _make_sample_docx_paragraph_bytes()
    result = parse_schedule_bytes("notes_schedule.docx", docx_bytes)

    assert result["imported_count"] == 2
    assert result["source_format"] == "docx"

    c1, c2 = result["cases"]
    assert c1["case_label"] == "Case 1"
    assert c1["primary_diagnosis"] == "Invasive ductal carcinoma, Grade 3"
    assert c1["specimen"] == "Left breast lumpectomy"
    assert c1["biomarkers"]["er"] == "Negative (0%)"
    assert c1["biomarkers"]["pr"] == "Negative (0%)"
    assert c1["biomarkers"]["her2"] == "Positive (IHC 3+)"
    assert c1["key_takeaway"] == "Review neoadjuvant anti-HER2 response."

    assert c2["case_label"] == "Case 2"
    assert c2["specimen"] == "Right breast excisional biopsy"
    assert c2["primary_diagnosis"] == "Atypical ductal hyperplasia"
    assert c2["key_takeaway"] == "Assess need for surgical re-excision."

    # PHI line inside paragraph schedule must also be stripped
    cases_json = json.dumps(result["cases"])
    assert "Secret Patient" not in cases_json
    assert any("phi" in w.lower() for w in result["warnings"])


# ---------------------------------------------------------------------------
# Error Handling
# ---------------------------------------------------------------------------


def test_import_schedule_error_handling_api_and_unit():
    """Unsupported extensions (.txt) and corrupt .xlsx bytes return HTTP 400 / ValueError."""
    # Unsupported extension via API
    resp_txt = client.post(
        "/api/import-schedule",
        files={"file": ("schedule.txt", b"Case 1: IDC", "text/plain")},
    )
    assert resp_txt.status_code == 400

    # Corrupt .xlsx bytes via API
    resp_corrupt = client.post(
        "/api/import-schedule",
        files={
            "file": (
                "corrupt.xlsx",
                b"not a valid zip or xlsx payload",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        },
    )
    assert resp_corrupt.status_code == 400

    # Unit-level ValueError checks
    with pytest.raises(ValueError):
        parse_schedule_bytes("schedule.txt", b"Case 1: IDC")

    with pytest.raises(ValueError):
        parse_schedule_bytes("corrupt.xlsx", b"definitely corrupt bytes")
