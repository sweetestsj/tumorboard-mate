# TumorBoard Mate

**100% Offline, HIPAA-Friendly Breast Pathology Tumor Board PowerPoint Generator**

TumorBoard Mate helps surgical pathologists rapidly assemble clean, publication-grade 16:9 PowerPoint (`.pptx`) decks for multidisciplinary breast tumor board conferences — completely locally on their own workstation.

---

## Mission & Clinical Safety

- **Zero Clinical-Nuance Risk**: TumorBoard Mate never computes Nottingham grades, pTNM stages, biomarker scores, or diagnostic interpretations. It purely formats and lays out the exact text and photomicrographs entered by the pathologist.
- **Pathology-First Image Handling**: Natively decodes microscopy **TIFF** (`.tif`, `.tiff`, including 16-bit and multi-page TIFFs), **PNG**, **JPEG**, and **WEBP** entirely in memory via Pillow. Defaults to **Full Field (`contain`)** framing so critical microscopic features are never cropped, with an optional **Fill Frame (`cover`)** mode.
- **Hospital Template Preservation**: Upload your institution's branded `.pptx` template and TumorBoard Mate appends slides onto its blank layout without overwriting the slide master, logos, or master backgrounds.

---

## Privacy & 100% Offline Guarantee

- **Localhost Only**: Strictly binds to `127.0.0.1:8765` — never exposed to external network interfaces.
- **Zero Outbound Network Requests**: Zero CDNs, zero external fonts, zero analytics, zero cloud APIs.
- **Strict Security Headers**: Every HTTP response enforces a locked-down Content Security Policy (`default-src 'self'`), `X-Content-Type-Options: nosniff`, `Referrer-Policy: no-referrer`, and `Cache-Control: no-store` on all `/api/*` endpoints.
- **In-Memory Processing**: Uploaded photomicrographs and hospital templates are processed strictly in RAM without writing temporary patient files to disk.

---

## Quick Start

### macOS / Linux
```bash
chmod +x run.sh
./run.sh
```

### Windows
Double-click `run.bat` or run in Command Prompt:
```bat
run.bat
```

The launcher automatically creates a local `.venv`, installs dependencies from `requirements.txt`, starts the offline server on `http://127.0.0.1:8765`, and opens your browser.

---

## Key Features

- **Structured Breast Pathology Case Editor**: Supports Primary Diagnosis, Specimen, Nottingham Grade, Tumor Size, DCIS, LVI, Margins, Lymph Nodes, pTNM Stage, Prior Biopsy/Tx, Clinical/Imaging Context, Key Takeaway, and Biomarker Profile (ER, PR, HER2 IHC/ISH, Ki-67, Additional IHC). Empty fields are automatically omitted from slides.
- **Photomicrograph Annotations**: Draw high-contrast arrows, circles/ellipses, and callout text pills directly on photomicrographs; annotations are baked cleanly into exported PowerPoint images before framing.
- **Flexible Slide Layouts & Custom Header/Footer**: Choose between **Two-Slide Mode** (Case Summary + Photomicrograph grid) and **Combined 1-Slide Mode** (summary + biomarkers alongside 1–2 photos, with clean spillover slides for 3+ photos), plus customizable hospital header and footer text.
- **Smart Photomicrograph Auto-Grids**: Automatically arranges 1, 2, 3, or 4 photos per slide with `Stain • Magnification` pill badges and captions, spilling cleanly onto additional slides when a case has 5+ photos (`Photos 1–4 of 6`, etc.).
- **Coordinator Schedule Import (`.xlsx` / `.docx`)**: Import de-identified tumor board case lists from Excel spreadsheets or Word documents in memory, with an automatic HIPAA PHI column guard that skips Patient Name, MRN, DOB, and SSN columns.
- **Live Slide Preview & 4 Clinical Color Themes**: Preview slides live in the browser across Clinical Navy, Surgical Teal, Academic Burgundy, and Neutral Slate.
- **Sample Cases & Local Session JSON**: Load 3 realistic de-identified breast pathology sample cases with one click, and save/restore work locally as `.json`.

---

## Testing

```bash
.venv/bin/pytest -v
```
