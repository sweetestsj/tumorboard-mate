# TumorBoard Mate

**100% Offline, HIPAA-Friendly Breast Pathology Tumor Board PowerPoint Generator**

TumorBoard Mate helps surgical pathologists rapidly assemble clean, publication-grade 16:9 PowerPoint (`.pptx`) decks for multidisciplinary breast tumor board conferences — completely locally on their own workstation.

---

## Mission & Clinical Safety

- **Zero Clinical-Nuance Risk**: TumorBoard Mate never computes Nottingham grades, pTNM stages, biomarker scores, or diagnostic interpretations. It uses a 100% deterministic, rule-based pathology parser to structure and format only the exact text and photomicrographs entered by the pathologist — with zero AI/LLM hallucination risk.
- **Automatic PHI & Boilerplate Filtering**: The rule-based parser automatically strips patient identifiers (names, MRNs, DOBs, SSNs) and repetitive EHR/LIS boilerplate headers, footers, and sign-out disclaimers before rendering slides.
- **Pathology-First Image Handling**: Natively decodes microscopy **TIFF** (`.tif`, `.tiff`, including 16-bit and multi-page TIFFs), **PNG**, **JPEG**, and **WEBP** entirely in memory via Pillow. Defaults to **Full Field (`contain`)** framing so critical microscopic features are never cropped, with an optional **Fill Frame (`cover`)** mode.
- **Hospital Format & Template Preservation**: Generates decks matching the exact hospital tumor board `.pptx` format (4:3 / 16:9 client layout) with optional institution `.pptx` template support.

---

## Privacy & 100% Offline Guarantee

- **Localhost Only**: Strictly binds to `127.0.0.1:7964` — never exposed to external network interfaces.
- **Zero Outbound Network Requests**: Zero CDNs, zero external fonts, zero analytics, zero cloud APIs or LLM calls.
- **Strict Security Headers**: Every HTTP response enforces a locked-down Content Security Policy (`default-src 'self'`), `X-Content-Type-Options: nosniff`, `Referrer-Policy: no-referrer`, and `Cache-Control: no-store` on all `/api/*` endpoints.
- **In-Memory Processing**: Uploaded photomicrographs and hospital templates are processed strictly in RAM without writing temporary patient files to disk.

---

## Quick Start

### Docker (Recommended)
```bash
docker compose up
```
*(Or run detached in the background: `docker compose up -d --build`.)*
Open `http://127.0.0.1:7964` in your browser. The container runs non-root with a read-only filesystem and binds strictly to `127.0.0.1:7964`.

### macOS / Linux (Native Python)
```bash
chmod +x run.sh
./run.sh
```

### Windows
Double-click `run.bat` or run in Command Prompt:
```bat
run.bat
```

The launcher automatically creates a local `.venv`, installs dependencies from `requirements.txt`, starts the offline server on `http://127.0.0.1:7964`, and opens your browser.

---

## Key Features

- **Categorized Case Workflow (`+ Add Cancer Case` / `+ Add High-Risk Case`)**: Organize tumor board cases cleanly into Cancer and High-Risk sections with automatic numbering and section dividers.
- **Unlimited Free-Text Blocks per Case**: Paste raw pathology reports directly from your LIS/EHR across as many free-text blocks as needed per case (e.g., Core Biopsy, Resection, Prior Pathology, Biomarkers, or Additional Notes).
- **Deterministic Rule-Based Pathology Parser**: Automatically extracts structured clinical bullets, specimens, diagnoses, biomarkers (ER, PR, HER2, Ki-67), and staging while filtering out PHI and EHR boilerplate — completely offline and reproducible.
- **Exact Hospital `.pptx` Export & Page-by-Page Copyable/Editable Text**: Generates presentation-ready `.pptx` slides matching the exact hospital tumor board layout, alongside a live slide-by-slide preview with copyable and editable text for rapid last-minute tweaks.
- **Optional Photomicrographs & Annotations**: Attach microscopy images (`TIFF`, `PNG`, `JPEG`, `WEBP`) to any case and draw high-contrast arrows, circles/ellipses, and callout text pills directly on images; annotations are baked cleanly into exported PowerPoint slides before framing.
- **Sample Cases & Local Session JSON**: Load realistic de-identified breast pathology sample cases with one click, and save/restore work locally as `.json`.

---

## Project Structure

- `app/` — FastAPI backend, deterministic rule-based text parser (`text_parser.py`), hospital-format `.pptx` engine (`client_pptx_engine.py`), and sample data (`client_sample_data.py`).
- `static/` — Single-file offline web UI (`index.html`).
- `resources/` — Reference client input documents and hospital `.pptx` format templates.
- `tests/` — Automated pytest suite covering the parser, PPTX engine, and API endpoints.

---

## Testing

```bash
.venv/bin/pytest -v
```

