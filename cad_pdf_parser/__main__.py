"""CLI entry point for CAD PDF Parser.

Usage:
    python -m cad_pdf_parser path/to/file.pdf --ocr --format json -o out.json
    python -m cad_pdf_parser path/to/file.pdf --format markdown
    python -m cad_pdf_parser --ocr-status
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import List, Optional

from . import __version__, build_document_chunks, extract_document, get_ocr_status


def _to_markdown(doc, include_chunks: bool = False, max_chars: int = 900) -> str:
    parts: List[str] = [
        f"# {doc.file_name}",
        "",
        f"- **Section:** `{doc.section}`",
        f"- **Role:** `{doc.doc_role}`",
        f"- **Pages:** {len(doc.pages)} (SHX recovered: {doc.shx_recovered_count}, OCR recovered: {doc.ocr_recovered_count})",
        f"- **Tables:** {len(doc.tables)}",
        f"- **Unreadable pages:** {len(doc.unverified_pages)}",
        "",
    ]
    for pg in doc.pages:
        parts.append(f"## {pg.location} (`{pg.source_layer}`)")
        parts.append("")
        parts.append(pg.text.strip() or "_(empty page)_")
        parts.append("")

    if doc.tables:
        parts.append("## Extracted Tables")
        parts.append("")
        for idx, tbl in enumerate(doc.tables, start=1):
            parts.append(f"### Table {idx}: {tbl.location} (`{tbl.role}`)")
            parts.append("")
            if tbl.headers:
                hdr = [str(c).replace("|", "\\|") for c in tbl.headers]
                parts.append("| " + " | ".join(hdr) + " |")
                parts.append("| " + " | ".join("---" for _ in hdr) + " |")
                for row in tbl.rows:
                    padded = [str(row[i] if i < len(row) else "").replace("|", "\\|") for i in range(len(hdr))]
                    parts.append("| " + " | ".join(padded) + " |")
                parts.append("")

    if include_chunks:
        chunks = build_document_chunks(doc, max_chars=max_chars)
        parts.append(f"## Structural Chunks ({len(chunks)})")
        parts.append("")
        for ch in chunks:
            parts.append(f"### Chunk #{ch['chunk_index']} — {ch['page_label']} | {ch['section_path']}")
            parts.append("")
            parts.append(ch["content"])
            parts.append("")

    return "\n".join(parts)


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="cad-pdf-parser",
        description="Deterministic offline parser for CAD/engineering PDFs (A4–A0), SHX /Annots, GOST 21.110 specs, DOCX, XLSX/XLS, and Markdown.",
    )
    parser.add_argument("input_file", nargs="?", help="Path to .pdf, .docx, .xlsx, .xlsm, .xls, or .md file")
    parser.add_argument("--ocr", action="store_true", help="Enable offline RapidOCR (PP-OCRv5/v4) fallback on unreadable pages")
    parser.add_argument("--format", choices=["json", "markdown", "text"], default="markdown", help="Output format (default: markdown)")
    parser.add_argument("--chunks", action="store_true", help="Include structural FTS5/RAG chunks in output")
    parser.add_argument("--max-chars", type=int, default=900, help="Target max characters per chunk (default: 900)")
    parser.add_argument("-o", "--output", help="Optional output file path (UTF-8). Prints to stdout if omitted.")
    parser.add_argument("--ocr-status", action="store_true", help="Print offline OCR & PDF renderer status and exit")
    parser.add_argument("--version", action="version", version=f"cad-pdf-parser {__version__}")

    args = parser.parse_args(argv)

    if args.ocr_status:
        print(json.dumps(get_ocr_status(), ensure_ascii=False, indent=2))
        return 0

    if not args.input_file:
        parser.print_help()
        return 1

    fp = Path(args.input_file)
    if not fp.is_file():
        print(f"Error: file not found: {fp}", file=sys.stderr)
        return 2

    doc = extract_document(fp, ocr_scans=args.ocr)

    if args.format == "json":
        payload = doc.to_cache_dict()
        payload["file_name"] = doc.file_name
        if args.chunks:
            payload["chunks"] = build_document_chunks(doc, max_chars=args.max_chars)
        out_str = json.dumps(payload, ensure_ascii=False, indent=2)
    elif args.format == "text":
        out_str = doc.full_text
    else:
        out_str = _to_markdown(doc, include_chunks=args.chunks, max_chars=args.max_chars)

    if args.output:
        out_p = Path(args.output)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(out_str, encoding="utf-8")
        print(f"Saved output to: {out_p}")
    else:
        print(out_str)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
