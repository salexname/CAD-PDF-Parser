"""Basic usage example for cad_pdf_parser."""

import json
import sys
from pathlib import Path

from cad_pdf_parser import (
    build_document_chunks,
    extract_document,
    get_ocr_status,
)


def main() -> None:
    if len(sys.argv) < 2:
        print("Usage: python examples/basic_usage.py <path-to-pdf-or-docx> [--ocr]")
        print("OCR status:", json.dumps(get_ocr_status(), ensure_ascii=False))
        return

    file_path = Path(sys.argv[1])
    use_ocr = "--ocr" in sys.argv[2:]

    doc = extract_document(file_path, ocr_scans=use_ocr)
    print(f"File: {doc.file_name}")
    print(f"Section: {doc.section} | Role: {doc.doc_role} | SHA256: {doc.sha256[:12]}...")
    print(f"Pages: {len(doc.pages)} (SHX: {doc.shx_recovered_count}, OCR: {doc.ocr_recovered_count})")
    print(f"Tables: {len(doc.tables)} | Unverified pages: {len(doc.unverified_pages)}")

    chunks = build_document_chunks(doc, max_chars=900)
    print(f"Structural chunks: {len(chunks)}")
    for ch in chunks[:3]:
        print(f"  [{ch['page_label']}] {ch['section_path']} -> {ch['content'][:100]}...")


if __name__ == "__main__":
    main()
