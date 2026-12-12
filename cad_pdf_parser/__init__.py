"""CAD PDF Parser — deterministic offline parser for CAD/engineering PDFs and office documents."""

from .chunker import build_document_chunks, detect_heading
from .extractors import (
    EXTRACTOR_PARSER_VERSION,
    ExtractedDocument,
    ExtractedTable,
    PageRecord,
    compute_sha256,
    detect_printed_page_number,
    detect_section,
    extract_document,
    get_ocr_status,
)

__version__ = EXTRACTOR_PARSER_VERSION

__all__ = [
    "__version__",
    "EXTRACTOR_PARSER_VERSION",
    "ExtractedDocument",
    "ExtractedTable",
    "PageRecord",
    "build_document_chunks",
    "compute_sha256",
    "detect_heading",
    "detect_printed_page_number",
    "detect_section",
    "extract_document",
    "get_ocr_status",
]
