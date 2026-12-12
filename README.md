# CAD PDF Parser

[English](README.md) | [Русский](README.ru.md)

[![Tests](https://github.com/salexname/CAD-PDF-Parser/actions/workflows/tests.yml/badge.svg)](https://github.com/salexname/CAD-PDF-Parser/actions/workflows/tests.yml)
[![Python](https://img.shields.io/badge/Python-3.10%20--%203.14-blue.svg)](#installation)
[![OCR](https://img.shields.io/badge/OCR-RapidOCR%20%28PP--OCRv5%20ONNX%29-green.svg)](#three-layer-pdf-extraction-pipeline)
[![Lightweight](https://img.shields.io/badge/No%20Docker%20%7C%20No%20Java%20%7C%20No%20PyTorch-orange.svg)](#architecture-comparison)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Parser Version](https://img.shields.io/badge/Parser-v0.9.14-informational.svg)](#data-model)

Deterministic, 100% offline Python parser for CAD, engineering, and construction documentation (`.pdf`, `.docx`, `.xlsx`, `.xlsm`, `.xls`, `.md`) on Windows and Linux. Built for real-world CAD drawings (`A4–A0` exported from AutoCAD, nanoCAD, Revit, KOMPAS-3D, etc.), **GOST 21.110** equipment specifications, demolition Bills of Quantities (BoQ / ВОР), explanatory notes, and scanned technical documents with round office stamps — **with zero Docker, Java, Poppler, PyTorch, PaddlePaddle, or OpenCV dependencies**.

---

## Key Features

* **Three-Layer PDF Reading:** native text layer (`PyMuPDF` → `pypdfium2` → `pypdf`) + CAD SHX text annotations (`/Annots`, `PDFSHX=1`) + targeted offline OCR (`RapidOCR` running ONNX **PaddleOCR `PP-OCRv5`** weights for Cyrillic `ESLAV`/`CYRILLIC`, with automatic fallback to `PP-OCRv4`).
* **Large-Format CAD Support (`A2–A0`):** automatic overlapping tile grid rendering for OCR with seam deduplication, raised `pypdf` token limits (`100,000,000`) for dense vector drawings, and a coordinate-based X/Y table builder that never stalls on heavy geometry.
* **Per-Page Smart OCR Triage:** only genuinely unreadable pages are routed to OCR — empty scans (`< 20` chars), broken `ToUnicode` CMap / mojibake (`\uFFFD`, PUA, Latin-1 artifacts), large raster images (`≥ 45%` of page area over sparse text), title-block-only drawings (`> 1,500` vector primitives), and outlined-font drawings (`≥ 400` vector primitives with `< 85` chars).
* **Blue & Purple Stamp Removal without OpenCV:** pure `Pillow + numpy` preprocessing strips round blue/purple office stamps (`≥ 0.08%` tile area) on scanned documents before OCR, followed by an automatic high-contrast retry with Cyrillic text-quality scoring on faint scans.
* **`XY-Cut++` Reading Order & Dehyphenation:** multi-column CAD general notes and two-column reports are read column-by-column top-to-bottom; enables `PyMuPDF TEXT_DEHYPHENATE` plus safe Cyrillic line-wrap dehyphenation that preserves project ciphers, standard codes, and genuine compound hyphens.
* **Engineering Table Parsers:** coordinate-driven **GOST 21.110** specification parser (with `m²`/`m³` superscript merging and `/Annots` support), demolition BoQ detector, multi-page `SUMMARY` table merger, and vertically merged cell forward-fill.
* **Structure-Aware Chunking for FTS5 / RAG:** `cad_pdf_parser.chunker` emits chunks with heading hierarchy paths, dual PDF page numbering (physical + printed), and automatic filtering of repeating top/bottom running headers & footers (`≥ 50%` of pages) without mutating raw page text.
* **Fast Caching & Read-Only Integrity:** JSON-serializable extraction cache keyed by `SHA256 + ocr_mode + EXTRACTOR_PARSER_VERSION`, with a strict before/after SHA256 read-only invariant check on every input file.

---

## Three-Layer PDF Extraction Pipeline

```text
Input PDF (read-only + SHA256 check)
  │
  ├─► Layer 1: Native Text + Tables
  │     PyMuPDF (TEXT_DEHYPHENATE + XY-Cut++) ──(fallback)──► pypdfium2 ──► pypdf
  │     • GOST 21.110 specification parser (header X-bounds + m²/m³ superscript merge)
  │     • Demolition BoQ (ВОР) parser
  │     • find_tables() + X/Y coordinate fallback for heavy CAD sheets
  │
  ├─► Layer 2: CAD SHX /Annots (/Contents)
  │     Instant recovery of SHX text exported with PDFSHX=1
  │
  ├─► Per-Page Triage
  │     Empty scan | Broken ToUnicode/mojibake | Raster ≥ 45% | Outlined vector text
  │        │
  │        ▼ (flagged pages only when ocr_scans=True)
  ├─► Layer 3: Offline RapidOCR (PP-OCRv5 ESLAV/CYRILLIC, ONNX CPU)
  │     • Overlapping A2–A0 tile rendering (230 DPI) + seam deduplication
  │     • Pass 2: Blue/purple office stamp removal (Pillow + numpy)
  │     • Pass 3: Contrast-enhanced retry + text quality selection
  │
  └─► Post-Processing
        • Safe line-wrap dehyphenation (_dehyphenate_extracted_text)
        • Multi-page SUMMARY table merging & merged-cell forward fill
        • Engineering discipline & document role detection
        • Structural chunking (chunker.py) with repeating header/footer filtering
```

---

## Architecture Comparison

| Capability | CAD PDF Parser (`v0.9.14`) | Typical OCR / VLM Parsers (`dedoc`, `Docling`, `OpenDataLoader`, `nopaddle`) |
| :--- | :--- | :--- |
| **Stack & Footprint** | Pure Python + ONNX (~80–100 MB with OCR) | Java 11+, Poppler, OpenCV, PyTorch/PaddlePaddle, or 1.3–3.7 GB VLMs |
| **Python Compatibility** | Python 3.10 – 3.14 (Windows / Linux, CPU-only) | Often capped at Python ≤ 3.12–3.13; GPU recommended for speed |
| **CAD `PDFSHX=1` (`/Annots`)** | Extracted directly in milliseconds | Unsupported (forces full-sheet OCR) |
| **Large CAD Sheets (`A2–A0`)** | High-DPI overlapping tile grid + deduplication | Full-page render or downscaling to `800×800 px` |
| **GOST 21.110 & BoQ Tables** | Built-in coordinate parsers + `m²`/`m³` repair | Generic table detection only |
| **Title Blocks & Headers** | Preserved in raw page text; filtered only in chunks | Often discarded completely by layout detectors |

---

## Installation

### Core package (digital PDFs, CAD SHX, DOCX, XLSX/XLS, Markdown)

```bash
git clone https://github.com/salexname/CAD-PDF-Parser.git
cd CAD-PDF-Parser
pip install -e .
```

Or directly from GitHub:

```bash
pip install "git+https://github.com/salexname/CAD-PDF-Parser.git"
```

Or install dependencies directly:

```bash
pip install -r requirements.txt
```

### With optional offline OCR (scans & outlined CAD fonts)

```bash
pip install -e ".[ocr]"
# or directly from GitHub:
pip install "cad-pdf-parser[ocr] @ git+https://github.com/salexname/CAD-PDF-Parser.git"
```

Or:

```bash
pip install -r requirements.txt -r requirements-ocr.txt
```

---

## Quick Start

### Python API

```python
from pathlib import Path
from cad_pdf_parser import (
    build_document_chunks,
    extract_document,
    get_ocr_status,
)

# Check offline OCR & PDF renderer availability
print(get_ocr_status())

# Parse a PDF (native layer + CAD /Annots + targeted offline OCR)
doc = extract_document(
    Path("project-HVAC.pdf"),
    ocr_scans=True,
)

print(f"Section: {doc.section} | Role: {doc.doc_role} | Pages: {len(doc.pages)}")
print(f"Recovered — SHX: {doc.shx_recovered_count}, OCR: {doc.ocr_recovered_count}")
print(f"Tables: {len(doc.tables)} | Unreadable pages: {len(doc.unverified_pages)}")

# Serialize to SHA256 cache dict
cache_payload = doc.to_cache_dict()

# Build structural chunks for SQLite FTS5 or RAG pipelines
chunks = build_document_chunks(doc, max_chars=900)
for ch in chunks[:3]:
    print(ch["page_label"], "|", ch["section_path"], "->", ch["content"][:120])
```

### Command Line (CLI)

```bash
# Check OCR readiness
cad-pdf-parser --ocr-status
# or: python -m cad_pdf_parser --ocr-status

# Convert a CAD PDF to Markdown with offline OCR fallback
cad-pdf-parser drawing.pdf --ocr --format markdown -o drawing.md

# Export structured JSON with RAG/FTS5 chunks
cad-pdf-parser spec.pdf --format json --chunks -o spec.json
```

---

## Data Model

`extract_document()` returns an `ExtractedDocument` dataclass:

* `pages: List[PageRecord]` — per-page records with physical & printed page numbers, `source_layer` (`text` / `shx_annots` / `ocr` / `empty`), page dimensions in points (`width_pt`, `height_pt`), `needs_ocr`, and `needs_ocr_reason`.
* `pages_text: List[Tuple[str, str]]` — `(page_label, text)` pairs preserving full raw text (including stamps/title blocks for downstream auditing).
* `tables: List[ExtractedTable]` — extracted tables with normalized `headers`, `rows`, `location`, and classified `role` (`SPEC`, `DEMONTAGE_VOR`, `ESTIMATE`, `SUMMARY`, `UNKNOWN`).
* `section` / `doc_role` — automatically detected engineering discipline code and document role (`TEXT_DOC`, `SPEC`, `ESTIMATE`, `MIXED`).
* `to_cache_dict()` / `from_cache_dict()` — lossless serialization for SQLite/file caching tied to `EXTRACTOR_PARSER_VERSION`.

---

## Running Tests

```bash
python -m unittest discover -s tests -v
```

---

## Known Limitations

* **Purely scanned raster tables:** `RapidOCR` extracts lines accurately from scanned pages, but does not reconstruct cell grids from raster-only tables (digital PDFs and CAD SHX tables are fully structured).
* **Scanned multi-line math formulas:** raster equations are not converted to LaTeX (digital text formulas are extracted directly).
* **First-run OCR weights download:** on its first invocation, `RapidOCR` downloads the `PP-OCRv5` ONNX weights into the local cache; all subsequent runs are 100% offline.

---

## License & Notice

MIT License — see [LICENSE](LICENSE) for details.

*This is an independent open-source project and is not affiliated with or endorsed by Autodesk or any other CAD vendor.*
