"""Structure-aware deterministic document chunker.

Tracks heading hierarchy (section_heading, section_path, section_level) and dual PDF page numbers
without using slow LLM TOC generation. Respects Belarusian normative clause numbers (e.g., 8.2.1.2)
and protects editorial markers ('Измененная редакция') from creating false table headings.
"""
from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Tuple

from .extractors import ExtractedDocument


MD_HEADING_RE = re.compile(r"^(#{1,4})\s+(.+)$")
SECTION_RE = re.compile(r"^(?:РАЗДЕЛ|ГЛАВА|ПРИЛОЖЕНИЕ)\s+[А-ЯA-Z0-9.\-]+.*$", re.IGNORECASE)
CLAUSE_L1_RE = re.compile(r"^(\d{1,2})\s+[А-ЯA-Z].{2,110}$")
CLAUSE_L2_RE = re.compile(r"^(\d{1,2}\.\d{1,2})\s+.{2,130}$")
CLAUSE_L3_RE = re.compile(r"^(\d{1,2}\.\d{1,2}\.\d{1,2}(?:\.\d{1,2})?)\s+.+$")
EDITORIAL_MARKER_RE = re.compile(r"\(\s*измен[её]нная\s+редакция|\(\s*введен[ао]?\s+дополнительно", re.IGNORECASE)


def detect_heading(line: str, explicit_level: int = 0) -> Tuple[int, str]:
    """Returns (heading_level, clean_heading_text). Level 0 means regular body text."""
    s = (line or "").strip()
    if not s or len(s) > 160:
        return (0, "")
    if EDITORIAL_MARKER_RE.search(s):
        return (0, "")
    if explicit_level > 0:
        return (min(explicit_level, 4), s)
    m_md = MD_HEADING_RE.match(s)
    if m_md:
        return (len(m_md.group(1)), m_md.group(2).strip())
    if SECTION_RE.match(s):
        return (1, s)
    if CLAUSE_L1_RE.match(s) and not s.endswith("."):
        return (1, s)
    if CLAUSE_L2_RE.match(s) and not s.endswith("."):
        return (2, s)
    if CLAUSE_L3_RE.match(s) and len(s) <= 100 and not s.endswith("."):
        return (3, s)
    return (0, "")


def _update_stack(stack: List[Tuple[int, str]], level: int, heading: str) -> Tuple[str, str, int]:
    while stack and stack[-1][0] >= level:
        stack.pop()
    stack.append((level, heading))
    path = " → ".join(h for _, h in stack)
    return (heading, path, level)


def build_document_chunks(doc: ExtractedDocument, max_chars: int = 900) -> List[Dict[str, Any]]:
    """Builds ordered structural chunks suitable for SQLite FTS5 indexing and windowed retrieval."""
    chunks: List[Dict[str, Any]] = []
    heading_stack: List[Tuple[int, str]] = []
    chunk_idx = 0

    def flush(buf_lines: List[str], page_phys: Optional[int], page_log: Optional[int], page_lbl: str) -> None:
        nonlocal chunk_idx
        text = "\n".join(buf_lines).strip()
        if len(text) < 10:
            return
        cur_heading = heading_stack[-1][1] if heading_stack else doc.section
        cur_path = " → ".join(h for _, h in heading_stack) if heading_stack else f"{doc.section} ({doc.file_name})"
        cur_level = heading_stack[-1][0] if heading_stack else 0
        chunks.append(
            {
                "file_name": doc.file_name,
                "section": doc.section,
                "chunk_index": chunk_idx,
                "section_heading": cur_heading,
                "section_path": cur_path,
                "section_level": cur_level,
                "page_physical": page_phys,
                "page_logical": page_log,
                "page_label": page_lbl,
                "content": text,
            }
        )
        chunk_idx += 1

    # DOCX paragraphs preserve explicit Word heading styles
    if doc.file_ext == ".docx" and doc.docx_blocks:
        buf: List[str] = []
        buf_len = 0
        for exp_lvl, para in doc.docx_blocks:
            lvl, heading = detect_heading(para, explicit_level=exp_lvl)
            if lvl > 0:
                if buf:
                    flush(buf, 1, None, "Текст документа")
                    buf, buf_len = [], 0
                _update_stack(heading_stack, lvl, heading)
                buf.append(para)
                buf_len += len(para) + 1
            else:
                if buf_len + len(para) > max_chars and buf:
                    flush(buf, 1, None, "Текст документа")
                    buf, buf_len = [], 0
                buf.append(para)
                buf_len += len(para) + 1
        if buf:
            flush(buf, 1, None, "Текст документа")

        # Also index tables from DOCX as dedicated chunks
        for page in doc.pages:
            if page.location.startswith("Табл."):
                lines = [ln.strip() for ln in page.text.splitlines() if ln.strip()]
                buf, buf_len = [], 0
                for ln in lines:
                    if buf_len + len(ln) > max_chars and buf:
                        flush(buf, None, None, page.location)
                        buf, buf_len = [], 0
                    buf.append(ln)
                    buf_len += len(ln) + 1
                if buf:
                    flush(buf, None, None, page.location)
        return chunks

    # Detect repeating top/bottom headers & footers on multi-page PDFs (keeps doc.pages_text intact for artifact checks!)
    repeating_hf_keys = set()

    def _is_hf_candidate(s: str, is_outer_edge: bool) -> bool:
        if not s or detect_heading(s)[0] > 0:
            return False
        max_len = 110 if is_outer_edge else 55
        if len(s) > max_len:
            return False
        # Prose sentences ending with '.' (other than 'стр.' / 'г.' / 'мм.' / 'р.') are body text, not running headers
        if s.endswith(".") and not re.search(r"(?:стр|лист|изм|кол|подп|разраб|инв|взам|г|р)\.$", s, re.IGNORECASE):
            return False
        return True

    def _norm_hf_line(s: str) -> str:
        return re.sub(r"\d+", "#", re.sub(r"\s+", " ", s.strip().lower()))

    if doc.file_ext == ".pdf" and len(doc.pages) >= 4:
        from collections import Counter
        hf_counts: Counter = Counter()
        for pg in doc.pages:
            plines = [ln.strip() for ln in (pg.text or "").splitlines() if ln.strip()]
            if len(plines) < 5:
                continue
            edge_pairs = [
                (plines[0], True),
                (plines[1], False),
                (plines[-2], False),
                (plines[-1], True),
            ]
            seen_pg = set()
            for el, is_outer in edge_pairs:
                if not _is_hf_candidate(el, is_outer):
                    continue
                nk = _norm_hf_line(el)
                if len(nk) >= 4 and nk not in seen_pg:
                    seen_pg.add(nk)
                    hf_counts[nk] += 1
        min_pages_rep = max(3, int(len(doc.pages) * 0.5))
        repeating_hf_keys = {k for k, cnt in hf_counts.items() if cnt >= min_pages_rep}

    # General page-by-page structural chunking (PDF, XLSX, MD)
    for page in doc.pages:
        raw_lines = [ln.strip() for ln in (page.text or "").splitlines() if ln.strip()]
        if repeating_hf_keys and len(raw_lines) >= 5:
            lines = []
            last_idx = len(raw_lines) - 1
            for li, ln in enumerate(raw_lines):
                is_outer = (li == 0 or li == last_idx)
                is_inner_edge = (li == 1 or li == last_idx - 1)
                if (is_outer or is_inner_edge) and _is_hf_candidate(ln, is_outer):
                    if _norm_hf_line(ln) in repeating_hf_keys:
                        continue
                lines.append(ln)
        else:
            lines = raw_lines
        if not lines:
            continue
        buf: List[str] = []
        buf_len = 0
        for ln in lines:
            lvl, heading = detect_heading(ln)
            if lvl > 0:
                if buf:
                    flush(buf, page.page_physical, page.page_logical, page.location)
                    buf, buf_len = [], 0
                _update_stack(heading_stack, lvl, heading)
                buf.append(ln)
                buf_len += len(ln) + 1
            else:
                if buf_len + len(ln) > max_chars and buf:
                    flush(buf, page.page_physical, page.page_logical, page.location)
                    buf, buf_len = [], 0
                buf.append(ln)
                buf_len += len(ln) + 1
        if buf:
            flush(buf, page.page_physical, page.page_logical, page.location)

    return chunks
