"""Read-only document extractors v0.8.6 for .pdf, .docx, .xls, .xlsx, .xlsm, and .md files.

3-Layer PDF Extraction Pipeline:
1. Coordinate-sorted text layer via PyMuPDF (preferred, handles /Rotate 90/270), pypdfium2, or pypdf.
   Includes fast coordinate-based table recovery for large CAD sheets (A2, A3x3, A1, A0) without false
   'unverified PDF' alerts.
2. AutoCAD SHX /Annots -> /Contents recovery (reading-order sorted via PyMuPDF or pypdf).
3. Optional offline RapidOCR (Cyrillic-aware, det_limit_side_len=1600) with automatic overlapping tiling
   on wide/large CAD sheets (A2/A3x3/A1/A0) and smart trigger for scans, garbled CMap, and PDFSHX=0.

Features:
- Strictly Read-Only: verifies SHA256 before and after reading every file.
- Serializable cache representation (to_cache_dict / from_cache_dict) for instant SHA256 caching.
- Dual PDF page numbering with CAD-dimension guard (prevents 'печ. стр. 460').
"""
from __future__ import annotations

import hashlib
import importlib
import importlib.util
import io
import re
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import docx
import openpyxl
from pypdf import PdfReader


EXTRACTOR_PARSER_VERSION = "0.9.14"

SECTION_PATTERNS: List[Tuple[str, re.Pattern]] = [
    ("СМ", re.compile(r"(?:^|[\s_\-.(+/])(СМ|ЛС|ССР|СМЕТА|СМЕТЫ|ЛОКАЛЬН\w*\s*СМЕТ|РЕСУРСН)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ПОС", re.compile(r"(?:^|[\s_\-.(+/])(ПОС|ПРОЕКТ\s+ОРГАНИЗАЦИИ\s+СТРОИТЕЛЬСТВА|ОРГАНИЗАЦИ\w*\s+СТРОИТЕЛЬСТВА)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ИГИ", re.compile(r"(?:^|[\s_\-.(+/])(ИГИ|ИНЖЕНЕРНО[\s\-]+ГЕОЛОГИЧЕСК\w*)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ОБСЛ", re.compile(r"(?:^|[\s_\-.(+/])(ОБСЛ|ТЕХНИЧЕСК\w*\s+ЗАКЛЮЧЕНИ\w*|ЗАКЛЮЧЕНИ\w*\s+ПО\s+ОБСЛЕДОВАНИ\w*|РЕЗУЛЬТАТАМ\s+ОБСЛЕДОВАНИ\w*)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("АУС-ВН", re.compile(r"(?:^|[\s_\-.(+/])(АУС[\-\s]*ВН|ВИДЕОНАБЛЮДЕНИ\w*)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ЭК,ЭГ", re.compile(r"(?:^|[\s_\-.(+,/])(ЭК[\s,_\-]+ЭГ|ЭК|ЭГ|ЗАЗЕМЛЕНИ\w*\s+И\s+МОЛНИЕЗАЩИТ\w*)(?:$|[\s_\-.,)0-9/])", re.IGNORECASE)),
    ("ТЗ", re.compile(r"(?:^|[\s_\-.(+/])(ТЗ|ЗАДАНИ[ЕЯ]\s+НА\s+ПРОЕКТИРОВАН\w*|ТЕХНИЧЕСК\w*\s+ЗАДАНИ\w*)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ТУ", re.compile(r"(?:^|[\s_\-.(+/])(ТУ|ТЕХНИЧЕСК\w*\s+УСЛОВИ[ЯЙ]\s+НА\s+(?:ПРИСОЕДИНЕН|ПОДКЛЮЧЕН|ЭЛЕКТРОСНАБЖ|ГАЗОСНАБЖ|ВОДОСНАБЖ)\w*)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ПЗ", re.compile(r"(?:^|[\s_\-.(+/])(ПЗ|ОПЗ|ПОЯСНИТЕЛЬНАЯ\s+ЗАПИСКА|ТЭО)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ТМ", re.compile(r"(?:^|[\s_\-.(+/])(ТМ|ТЕПЛОМЕХАНИЧ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ОВ", re.compile(r"(?:^|[\s_\-.(+/])(ОВ|ОВИК|ОТОПЛЕНИ\w*\s+И\s+ВЕНТИЛЯЦИ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ВК", re.compile(r"(?:^|[\s_\-.(+/])(ВК|НВК|ВОДОСНАБЖЕНИ|КАНАЛИЗАЦИ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("КМ", re.compile(r"(?:^|[\s_\-.(+/])(КМ|КОНСТРУКЦИИ\s+МЕТАЛЛИЧЕСКИЕ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("КЖ", re.compile(r"(?:^|[\s_\-.(+/])(КЖ|КОНСТРУКЦИИ\s+ЖЕЛЕЗОБЕТОННЫЕ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("АС", re.compile(r"(?:^|[\s_\-.(+/])(АС|АР|КР|АРХИТЕКТУРНО)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ЭМ", re.compile(r"(?:^|[\s_\-.(+/])(ЭМ|ЭО|ЭОМ|ЭС|ЭЛЕКТРОСНАБЖЕНИ|ЭЛЕКТРООБОРУД)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("АГСВ", re.compile(r"(?:^|[\s_\-.(+/])(АГСВ|АВТОМАТИЗАЦ\w*\s+СИСТЕМ\w*\s+ГАЗ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("АОВ", re.compile(r"(?:^|[\s_\-.(+/])(АОВ|АВТОМАТИЗАЦ\w*\s+ОТОПЛЕН)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("АТМ", re.compile(r"(?:^|[\s_\-.(+/])(АТМ|АК|АВТОМАТИЗАЦИ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ООС", re.compile(r"(?:^|[\s_\-.(+/])(ООС|ОХРАНА\s+ОКРУЖАЮЩЕЙ\s+СРЕДЫ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ЭПП", re.compile(r"(?:^|[\s_\-.(+/])(ЭПП|ЭКОЛОГИЧЕСКИЙ\s+ПАСПОРТ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ПБ", re.compile(r"(?:^|[\s_\-.(+/])(ПБ|ПОЖАРНОЙ\s+БЕЗОПАСНОСТИ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ИТМГО", re.compile(r"(?:^|[\s_\-.(+/])(ИТМГО|ГРАЖДАНСКОЙ\s+ОБОРОНЫ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ЭЭ", re.compile(r"(?:^|[\s_\-.(+/])(ЭЭ|ЭНЕРГЕТИЧЕСК\w*\s+ЭФФЕКТИВНОСТ)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ГП", re.compile(r"(?:^|[\s_\-.(+/])(ГП|ГЕНПЛАН|ГЕНЕРАЛЬН\w*\s+ПЛАН)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
    ("ТНПА", re.compile(r"(?:^|[\s_\-.(+/])(СН|СП|ТКП|СТБ|ГОСТ|ЭкоНиП)(?:$|[\s_\-.)0-9/])", re.IGNORECASE)),
]

_OCR_LOCK = threading.Lock()
_RAPIDOCR_SINGLETON: Any = None
_RAPIDOCR_ENGINE_DESC: str = ""
_RAPIDOCR_INIT_ERR: Optional[str] = None


@dataclass
class PageRecord:
    location: str
    text: str
    page_physical: Optional[int] = None
    page_logical: Optional[int] = None
    source_layer: str = "text"  # text | shx_annots | ocr | empty
    width_pt: float = 0.0
    height_pt: float = 0.0
    needs_ocr: bool = False
    needs_ocr_reason: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "location": self.location,
            "text": self.text,
            "page_physical": self.page_physical,
            "page_logical": self.page_logical,
            "source_layer": self.source_layer,
            "width_pt": self.width_pt,
            "height_pt": self.height_pt,
            "needs_ocr": self.needs_ocr,
            "needs_ocr_reason": self.needs_ocr_reason,
        }

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "PageRecord":
        return cls(
            location=str(d.get("location") or ""),
            text=str(d.get("text") or ""),
            page_physical=d.get("page_physical"),
            page_logical=d.get("page_logical"),
            source_layer=str(d.get("source_layer") or "text"),
            width_pt=float(d.get("width_pt") or 0.0),
            height_pt=float(d.get("height_pt") or 0.0),
            needs_ocr=bool(d.get("needs_ocr", False)),
            needs_ocr_reason=str(d.get("needs_ocr_reason") or ""),
        )


@dataclass
class ExtractedTable:
    source_file: str
    location: str
    headers: List[str]
    rows: List[List[str]]
    role: str = "UNKNOWN"  # SPEC | ESTIMATE | SUMMARY | UNKNOWN

    def to_dict(self) -> Dict[str, Any]:
        return {
            "source_file": self.source_file,
            "location": self.location,
            "headers": list(self.headers),
            "rows": [list(r) for r in self.rows],
            "role": self.role,
        }

    @classmethod
    def from_dict(cls, d: Dict[str, Any], file_name: Optional[str] = None) -> "ExtractedTable":
        return cls(
            source_file=file_name or str(d.get("source_file") or ""),
            location=str(d.get("location") or ""),
            headers=[str(x) for x in (d.get("headers") or [])],
            rows=[[str(c) for c in r] for r in (d.get("rows") or [])],
            role=str(d.get("role") or "UNKNOWN"),
        )


@dataclass
class ExtractedDocument:
    file_path: str
    file_name: str
    file_ext: str
    sha256: str
    section: str
    doc_role: str  # SPEC | ESTIMATE | TEXT_DOC | MIXED
    pages_text: List[Tuple[str, str]] = field(default_factory=list)
    pages: List[PageRecord] = field(default_factory=list)
    docx_blocks: List[Tuple[int, str]] = field(default_factory=list)
    tables: List[ExtractedTable] = field(default_factory=list)
    unverified_pages: List[str] = field(default_factory=list)
    cad_notes: List[str] = field(default_factory=list)
    errors: List[str] = field(default_factory=list)
    shx_recovered_count: int = 0
    ocr_recovered_count: int = 0
    from_cache: bool = False

    @property
    def full_text(self) -> str:
        return "\n".join(t for _, t in self.pages_text)

    def to_cache_dict(self) -> Dict[str, Any]:
        return {
            "parser_version": EXTRACTOR_PARSER_VERSION,
            "file_ext": self.file_ext,
            "sha256": self.sha256,
            "section": self.section,
            "doc_role": self.doc_role,
            "pages": [p.to_dict() for p in self.pages],
            "docx_blocks": [[lvl, txt] for lvl, txt in self.docx_blocks],
            "tables": [t.to_dict() for t in self.tables],
            "unverified_pages": list(self.unverified_pages),
            "cad_notes": list(self.cad_notes),
            "errors": list(self.errors),
            "shx_recovered_count": self.shx_recovered_count,
            "ocr_recovered_count": self.ocr_recovered_count,
        }

    @classmethod
    def from_cache_dict(cls, d: Dict[str, Any], file_path: str, file_name: str) -> "ExtractedDocument":
        pages = [PageRecord.from_dict(x) for x in (d.get("pages") or [])]
        pages_text = [(p.location, p.text) for p in pages]
        tables = [ExtractedTable.from_dict(x, file_name=file_name) for x in (d.get("tables") or [])]
        docx_blocks = [(int(b[0]), str(b[1])) for b in (d.get("docx_blocks") or []) if len(b) >= 2]
        # Re-detect section in case file was renamed, keeping cached text
        sample_txt = "\n".join(t for _, t in pages_text[:3])
        section = detect_section(file_name, sample_txt)
        unv = [
            re.sub(r"^[^:(]+(?=\s*\(|:)", file_name, u, count=1) if not u.startswith(file_name) else u
            for u in (d.get("unverified_pages") or [])
        ]
        return cls(
            file_path=file_path,
            file_name=file_name,
            file_ext=str(d.get("file_ext") or Path(file_name).suffix.lower()),
            sha256=str(d.get("sha256") or ""),
            section=section,
            doc_role=str(d.get("doc_role") or "TEXT_DOC"),
            pages_text=pages_text,
            pages=pages,
            docx_blocks=docx_blocks,
            tables=tables,
            unverified_pages=unv,
            cad_notes=list(d.get("cad_notes") or []),
            errors=list(d.get("errors") or []),
            shx_recovered_count=int(d.get("shx_recovered_count") or 0),
            ocr_recovered_count=int(d.get("ocr_recovered_count") or 0),
            from_cache=True,
        )


def compute_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def get_ocr_status() -> Dict[str, Any]:
    """Reports whether offline RapidOCR (PP-OCRv5/v4 Cyrillic) and a PDF page renderer are available."""
    ocr_backend = None
    if _RAPIDOCR_ENGINE_DESC:
        ocr_backend = _RAPIDOCR_ENGINE_DESC
    elif importlib.util.find_spec("rapidocr") is not None:
        ocr_backend = "rapidocr (PP-OCRv5/v4 Cyrillic)"
    elif importlib.util.find_spec("rapidocr_onnxruntime") is not None:
        ocr_backend = "rapidocr_onnxruntime"

    renderer = None
    if importlib.util.find_spec("pymupdf") is not None:
        renderer = "pymupdf"
    elif importlib.util.find_spec("pypdfium2") is not None:
        renderer = "pypdfium2"

    available = bool(ocr_backend and renderer)
    if available:
        hint = f"Офлайн OCR готов ({ocr_backend} + {renderer})"
    elif not ocr_backend:
        hint = 'RapidOCR не установлен — выполните pip install "cad-pdf-parser[ocr]"'
    else:
        hint = "Для рендера PDF под OCR установите pymupdf или pypdfium2"

    return {
        "available": available,
        "backend": ocr_backend or "",
        "renderer": renderer or "",
        "hint": hint,
    }


def _get_rapidocr_engine() -> Tuple[Any, Optional[str]]:
    """Initializes RapidOCR with Cyrillic recognition (rapidocr v2+/v3+) or high-res det_limit_side_len (v1)."""
    global _RAPIDOCR_SINGLETON, _RAPIDOCR_ENGINE_DESC, _RAPIDOCR_INIT_ERR
    with _OCR_LOCK:
        if _RAPIDOCR_SINGLETON is not None:
            return _RAPIDOCR_SINGLETON, None
        if _RAPIDOCR_INIT_ERR is not None:
            return None, _RAPIDOCR_INIT_ERR

        # 1. Prefer unified `rapidocr` package with PP-OCRv5 (ESLAV / CYRILLIC) and fallback to PP-OCRv4 / default
        if importlib.util.find_spec("rapidocr") is not None:
            try:
                mod = importlib.import_module("rapidocr")
                cls = getattr(mod, "RapidOCR")
                lang_rec_enum = getattr(mod, "LangRec", None)
                ocr_ver_enum = getattr(mod, "OCRVersion", None)

                v5_ver = getattr(ocr_ver_enum, "PPOCRV5", None) if ocr_ver_enum is not None else None
                v4_ver = getattr(ocr_ver_enum, "PPOCRV4", None) if ocr_ver_enum is not None else None
                eslav_lang = getattr(lang_rec_enum, "ESLAV", None) if lang_rec_enum is not None else None
                cyr_lang = getattr(lang_rec_enum, "CYRILLIC", None) if lang_rec_enum is not None else None

                init_attempts = []
                if v5_ver is not None and eslav_lang is not None:
                    init_attempts.append((
                        "rapidocr (PP-OCRv5 ESLAV)",
                        {
                            "Det.ocr_version": v5_ver,
                            "Rec.ocr_version": v5_ver,
                            "Rec.lang_type": eslav_lang,
                            "Det.limit_side_len": 1600,
                            "Global.text_score": 0.4,
                        },
                    ))
                if v5_ver is not None and cyr_lang is not None:
                    init_attempts.append((
                        "rapidocr (PP-OCRv5 Cyrillic)",
                        {
                            "Det.ocr_version": v5_ver,
                            "Rec.ocr_version": v5_ver,
                            "Rec.lang_type": cyr_lang,
                            "Det.limit_side_len": 1600,
                            "Global.text_score": 0.4,
                        },
                    ))
                if eslav_lang is not None:
                    p_es = {"Rec.lang_type": eslav_lang, "Det.limit_side_len": 1600, "Global.text_score": 0.4}
                    if v4_ver is not None:
                        p_es["Rec.ocr_version"] = v4_ver
                    init_attempts.append(("rapidocr (PP-OCRv4 ESLAV)", p_es))
                if cyr_lang is not None:
                    init_attempts.append((
                        "rapidocr (Cyrillic)",
                        {
                            "Rec.lang_type": cyr_lang,
                            "Det.limit_side_len": 1600,
                            "Global.text_score": 0.4,
                        },
                    ))

                for desc, prm in init_attempts:
                    try:
                        _RAPIDOCR_SINGLETON = cls(params=prm)
                        _RAPIDOCR_ENGINE_DESC = desc
                        return _RAPIDOCR_SINGLETON, None
                    except Exception:
                        continue
                _RAPIDOCR_SINGLETON = cls()
                _RAPIDOCR_ENGINE_DESC = "rapidocr"
                return _RAPIDOCR_SINGLETON, None
            except Exception as exc:
                if importlib.util.find_spec("rapidocr_onnxruntime") is None:
                    _RAPIDOCR_INIT_ERR = f"Ошибка инициализации rapidocr: {exc}"
                    return None, _RAPIDOCR_INIT_ERR

        # 2. Fallback to `rapidocr_onnxruntime` (v1.x) with raised det_limit_side_len for wide CAD sheets
        if importlib.util.find_spec("rapidocr_onnxruntime") is not None:
            try:
                mod = importlib.import_module("rapidocr_onnxruntime")
                cls = getattr(mod, "RapidOCR")
                try:
                    _RAPIDOCR_SINGLETON = cls(det_limit_side_len=1600, text_score=0.4)
                except TypeError:
                    _RAPIDOCR_SINGLETON = cls()
                _RAPIDOCR_ENGINE_DESC = "rapidocr_onnxruntime"
                return _RAPIDOCR_SINGLETON, None
            except Exception as exc:
                _RAPIDOCR_INIT_ERR = f"Ошибка инициализации rapidocr_onnxruntime: {exc}"
                return None, _RAPIDOCR_INIT_ERR

        _RAPIDOCR_INIT_ERR = 'Пакет rapidocr / rapidocr-onnxruntime не установлен (выполните pip install "cad-pdf-parser[ocr]")'
        return None, _RAPIDOCR_INIT_ERR


def _raise_pypdf_limits() -> None:
    try:
        import pypdf
        cfg = pypdf.get_configuration()
        for attr in ("stream_parsing_work_maximum_count", "parsing_work_maximum_count", "max_token_count"):
            if hasattr(cfg, attr):
                setattr(cfg, attr, 100_000_000)
    except Exception:
        pass


def _is_garbled_text(text: str) -> bool:
    """Detects broken ToUnicode CMap / mojibake text layers that need OCR despite having > 20 chars."""
    s = re.sub(r"\s+", "", text or "")
    if len(s) < 20:
        return False
    bad_chars = sum(
        1 for ch in s
        if ch == "\ufffd" or (0xE000 <= ord(ch) <= 0xF8FF) or (ord(ch) < 32)
    )
    if bad_chars / len(s) >= 0.15:
        return True
    # Latin-1 extended mojibake (CP1251 decoded as Latin-1: ÀÁÂÃÄÅ...) with almost no real Cyrillic
    latin1_ext = sum(1 for ch in s if 0x00C0 <= ord(ch) <= 0x00FF)
    cyr = sum(1 for ch in s if ("\u0410" <= ch <= "\u044f") or ch in "Ёё")
    if latin1_ext >= 12 and latin1_ext / len(s) >= 0.25 and cyr < 5:
        return True
    return False


def _looks_like_stamp_only(text: str) -> bool:
    """Returns True if short CAD page text contains only title-block / stamp words."""
    s = (text or "").strip()
    if not s or len(s) > 180:
        return False
    stamp_words = ("изм", "кол.уч", "лист", "подп", "дата", "формат", "стадия", "инв", "взам", "разраб", "провер", "утв", "н.контр")
    low = s.lower()
    hits = sum(1 for w in stamp_words if w in low)
    return hits >= 2


def detect_printed_page_number(page_text: str, is_cad_sheet: bool = False) -> Optional[int]:
    """Detects logical (printed) page number from header/footer lines of a PDF page.

    On large CAD sheets (wider than A4), bare numbers like '460' (dimensions in mm) are ignored.
    """
    lines = [ln.strip() for ln in (page_text or "").splitlines() if ln.strip()]
    if not lines:
        return None
    candidates = lines[:2] + lines[-2:]
    explicit_pat = re.compile(r"^(?:стр\.?|страница|лист|с\.?)\s*№?\s*(\d{1,4})(?:\s*(?:из|/)\s*\d{1,4})?$", re.IGNORECASE)
    bare_pat = re.compile(r"^(?:[-–—]\s*)?(\d{1,3})(?:\s*[-–—])?$")

    for ln in reversed(candidates):
        m = explicit_pat.match(ln)
        if m:
            val = int(m.group(1))
            if 1 <= val <= (250 if is_cad_sheet else 3000):
                return val
    if is_cad_sheet:
        return None
    for ln in reversed(candidates):
        m = bare_pat.match(ln)
        if m:
            val = int(m.group(1))
            if 1 <= val <= 400:
                return val
    return None


def format_pdf_page_label(physical: int, logical: Optional[int]) -> str:
    if logical is not None and logical != physical:
        return f"Стр. {physical} PDF (печ. стр. {logical})"
    if logical is not None:
        return f"Стр. {physical} PDF (печ. {logical})"
    return f"Стр. {physical} PDF"


def detect_section(file_name: str, sample_text: str = "") -> str:
    for code, pat in SECTION_PATTERNS:
        if pat.search(file_name):
            return code
    head = sample_text[:1500]
    for code, pat in SECTION_PATTERNS:
        if pat.search(head):
            return code
    return "ОБЩ"


NON_SPEC_SECTIONS = frozenset({"ИГИ", "ОБСЛ", "ТНПА", "ООС", "ПОС", "ЭПП", "ОПЗ", "ПЗ", "ПБ", "ИТМГО", "ЭЭ", "ТЗ", "ТУ"})
SUMMARY_TABLE_MARKERS = (
    "основные показатели", "технико-экономические показатели", "тэп",
    "загрузка котлов", "режимы", "расчетный тепловой поток",
    "ведомость рабочих чертежей", "ведомость чертежей", "состав проекта",
    "содержание", "экспликация помещений", "экспликация зданий",
    "таблица водопотребления", "данные по производственному водопотреблению",
    "баланс существующих", "основные технические характеристики",
)


def classify_table_role(headers: List[str], rows: List[List[str]], file_name: str, section_hint: str = "") -> str:
    sec = section_hint or detect_section(file_name)
    joined_hdr = " ".join(headers).lower()
    joined_top = " ".join(" ".join(r) for r in rows[:4]).lower()
    combined = f"{file_name.lower()} {joined_hdr} {joined_top}"

    if sec in NON_SPEC_SECTIONS:
        return "SUMMARY"

    if any(sm in combined for sm in SUMMARY_TABLE_MARKERS):
        return "SUMMARY"

    # Reject tables whose first 2 headers are purely indicator/TEP tables (e.g. "Наименование показателей | Един. измер. | Количество до модерн.")
    if "показател" in joined_hdr and ("до модерн" in joined_hdr or "после модерн" in joined_hdr or "существующ" in joined_hdr):
        return "SUMMARY"

    estimate_markers = (
        "обоснование", "расценк", "нрр", "е8-", "е9-", "е16-", "е20-",
        "локальн", "смета", "стоимость", "всего затрат", "зарплата", "эксплуатация машин", "сметн"
    )
    spec_markers = (
        "спецификац", "позиция", "пози-ция", "наименование и техническая характеристика",
        "тип, марка", "код продукции", "код оборудо", "поставщик", "масса единицы", "масса, 1 ед",
        "ведомость разбираем", "ведомость тротуар", "ведомость элемент"
    )

    est_score = sum(1 for m in estimate_markers if m in combined)
    spec_score = sum(1 for m in spec_markers if m in combined)

    name_tokens = re.split(r"[\s_\-.]", file_name.lower())
    if est_score >= 2 or "смета" in file_name.lower() or "лс" in name_tokens:
        return "ESTIMATE"
    if spec_score >= 2 or "спец" in file_name.lower() or "со" in name_tokens:
        return "SPEC"
    if "ведомость объемов" in combined or "ведомость объёмов" in combined or "демонтажные работы" in combined:
        return "DEMONTAGE_VOR"
    if "ед" in joined_hdr and ("кол" in joined_hdr or "масс" in joined_hdr):
        if "испыт" in joined_top or "определение" in joined_top or "монолит" in joined_top or "скважин" in joined_top:
            return "SUMMARY"
        return "ESTIMATE" if est_score > spec_score else "SPEC"
    return "UNKNOWN"


def _normalize_cell(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


# ---------------------------------------------------------------------------
# Fast Coordinate-Based Table Extractors for CAD & ГОСТ 21.110 Spec Sheets (v0.8.0)
# ---------------------------------------------------------------------------
_TBL_HEADER_KEYWORDS = (
    "поз", "наименован", "обозначен", "тип", "марка", "ед", "единиц",
    "кол", "масса", "площад", "длина", "примечан", "показател", "поставщик",
    "расход", "количеств", "номер",
)
_TBL_STOP_KEYWORDS = (
    "изм. кол.уч", "кол.уч", "формат а", "инв. №", "инв.№", "взам. инв", "утвердил", "н.контр",
)


def _mul_mat2d(a: List[float], b: List[float]) -> List[float]:
    return [
        a[0] * b[0] + a[1] * b[2],
        a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2],
        a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4],
        a[4] * b[1] + a[5] * b[3] + b[5],
    ]


def _extract_gost_spec_table_from_spans(
    spans: List[Tuple[float, float, float, float, str]],
    file_name: str,
    location: str,
    section_hint: str = "",
    page_w_pt: float = 0.0,
    page_h_pt: float = 0.0,
) -> Optional[ExtractedTable]:
    """Parses standard ГОСТ 21.110 9-column specifications (*.СО) from (x0, y0, x1, y1, text) visual spans.

    Handles:
    - 2-3 line wrapped headers ('Пози-/ция', 'Коли-/чество', 'Ед. изме-/рения', 'Тип, марка / обозначение...')
    - AutoCAD /Annots (PDFSHX=1) and regular PDF text
    - Multi-line item descriptions glued cleanly onto parent rows
    - Subheaders ('Демонтаж', 'Основное оборудование', 'Трубопроводная арматура') preserved as context tags
    - Stops strictly before title block / stamp ('Изм.', 'Кол.уч', 'Формат А3', 'Разраб.')
    """
    if len(spans) < 12 or section_hint in NON_SPEC_SECTIONS:
        return None
    if max(page_w_pt, page_h_pt) > 1350.0:
        return None

    # Locate top header band (top 115 pt of page)
    header_band = [s for s in spans if s[3] <= 115.0 and s[0] >= 40.0]
    if len(header_band) < 5:
        return None

    hdr_joined = " ".join(s[4].lower() for s in header_band)
    has_name_hdr = ("наименован" in hdr_joined) and ("характеристик" in hdr_joined or "техническ" in hdr_joined)
    has_qty_hdr = ("коли" in hdr_joined or "кол." in hdr_joined)
    has_unit_hdr = ("единиц" in hdr_joined or "ед." in hdr_joined or "изме" in hdr_joined)
    if not (has_name_hdr and has_qty_hdr and has_unit_hdr):
        return None

    # Determine x-anchors of standard ГОСТ 21.110 columns from actual header spans
    col_x: Dict[str, float] = {}
    col_matchers = [
        ("pos", ("позиц", "пози-", "поз.")),
        ("name", ("наименован",)),
        ("mark", ("тип, марк", "обозначен", "опросного")),
        ("code", ("код оборуд", "код прод")),
        ("supplier", ("поставщик", "завод")),
        ("unit", ("единица", "ед. изме", "измерен", "изме-")),
        ("qty", ("количест", "коли-", "кол.")),
        ("mass", ("масса",)),
        ("note", ("примечан",)),
    ]
    for s in sorted(header_band, key=lambda it: (it[0], it[1])):
        sl = s[4].lower()
        for cname, kws in col_matchers:
            if cname not in col_x and any(kw in sl for kw in kws):
                col_x[cname] = s[0]

    if "name" not in col_x or "qty" not in col_x:
        return None

    # Ensure sensible fallback x for pos/mark/unit/mass/note relative to detected columns
    ordered_cols = ["pos", "name", "mark", "code", "supplier", "unit", "qty", "mass", "note"]
    present = [(c, col_x[c]) for c in ordered_cols if c in col_x]
    present.sort(key=lambda t: t[1])
    if len(present) < 4:
        return None

    # Build column intervals [left_x, right_x)
    col_names = [c for c, _ in present]
    col_bounds: List[Tuple[float, float]] = []
    for i, (cname, cx) in enumerate(present):
        if i == 0:
            left = 40.0
        else:
            prev_c, prev_x = present[i - 1]
            # Name column is wide (left-aligned text starts near prev_x and extends close to mark column)
            if prev_c == "name":
                left = cx - 22.0
            elif cname == "name":
                left = min(cx - 10.0, prev_x + 42.0)
            else:
                left = (prev_x + cx) * 0.5 - 4.0
        right = 1e6 if i == len(present) - 1 else 0.0
        col_bounds.append((left, right))
    for i in range(len(col_bounds) - 1):
        col_bounds[i] = (col_bounds[i][0], col_bounds[i + 1][0])

    # Determine bottom of header band (skip header text and '1 2 3 4 5 6 7 8 9' column-number row)
    hdr_max_y = max(s[3] for s in header_band if any(
        kw in s[4].lower() for _, kws in col_matchers for kw in kws
    ) or s[4].lower() in ("ция", "чество", "рения", "изделия,", "матерала", "материала", "единицы", "единица", "кг", "характеристика"))

    # Filter body spans strictly below header and right of left margin (skip rotated margin stamp x < 42)
    raw_body = [s for s in spans if s[1] > hdr_max_y + 2.0 and s[0] >= 42.0]
    orig_body = []
    _seen_sp_keys: set = set()
    for _sp in raw_body:
        _sk = (round(_sp[0] / 4.0), round(_sp[1] / 4.0), _sp[4].strip().lower())
        if _sk in _seen_sp_keys:
            continue
        _seen_sp_keys.add(_sk)
        orig_body.append(_sp)
    if not orig_body:
        return None

    def _assign_col(sx0: float) -> str:
        for (bl, br), cn in zip(col_bounds, col_names):
            if bl <= sx0 < br:
                return cn
        return col_names[-1]

    # NEW v0.8.3: Pre-merge superscript '2'/'3'/'²'/'³' onto adjacent 'м' unit spans
    # Prevents AutoCAD/PDF 'м³' + '10,3' from becoming unit='м' and qty='3 10,3' (-> 310.3!)
    _SUP_MAP = {"2": "2", "²": "2", "3": "3", "³": "3"}
    replaced_m: Dict[int, Tuple[float, float, float, float, str]] = {}
    consumed_sup_idx: set = set()
    for i_s, sp in enumerate(orig_body):
        t_clean = sp[4].strip()
        if t_clean.lower().rstrip(".") in ("м", "m") and _assign_col(sp[0]) == "unit":
            m_ym = (sp[1] + sp[3]) * 0.5
            best_j = -1
            best_dx = 1e9
            for j_s, cand in enumerate(orig_body):
                if j_s == i_s or j_s in consumed_sup_idx:
                    continue
                ct = cand[4].strip()
                if ct not in _SUP_MAP:
                    continue
                c_ym = (cand[1] + cand[3]) * 0.5
                dy = abs(c_ym - m_ym)
                dx_edge = cand[0] - sp[2]
                dx_orig = cand[0] - sp[0]
                if dy <= 10.5 and (-3.0 <= dx_edge <= 22.0 or 1.0 <= dx_orig <= 26.0):
                    if abs(dx_orig) < best_dx:
                        best_dx = abs(dx_orig)
                        best_j = j_s
            if best_j >= 0:
                consumed_sup_idx.add(best_j)
                sup_sp = orig_body[best_j]
                exp_digit = _SUP_MAP[sup_sp[4].strip()]
                replaced_m[i_s] = (sp[0], min(sp[1], sup_sp[1]), max(sp[2], sup_sp[2]), max(sp[3], sup_sp[3]), f"м{exp_digit}")

    body_spans = [replaced_m.get(i_s, sp) for i_s, sp in enumerate(orig_body) if i_s not in consumed_sup_idx]

    # Group body spans into visual lines (tolerance 8.5 pt)
    body_spans.sort(key=lambda s: (s[1], s[0]))
    vlines: List[Tuple[float, List[Tuple[float, float, float, float, str]]]] = []
    for s in body_spans:
        ym = (s[1] + s[3]) * 0.5
        if vlines and abs(ym - vlines[-1][0]) <= 8.5:
            vlines[-1][1].append(s)
        else:
            vlines.append((ym, [s]))

    std_headers = ["Позиция", "Наименование и техническая характеристика", "Тип, марка", "Ед. изм.", "Кол-во", "Масса ед., кг", "Раздел спецификации"]
    parsed_rows: List[List[str]] = []
    current_group = ""
    in_demontage = False
    in_kit_subitems = False
    pending_parent_name = ""
    pending_parent_mark = ""

    _NEW_ITEM_START_RE = re.compile(
        r"^(?:цилиндры|полуцилиндры|маты\s|съемные\s+полуфутляр|съёмные\s+полуфутляр|сталь\s+тонколист|"
        r"окраска\s|трубопровод|трубы\s|труба\s|кабель\s|провод\s|кран\s|клапан\s|фильтр\s|опора\s|"
        r"подвеска\s|задвижка\s|насос\s|котел\s|котёл\s|щит\s|шкаф\s|электроводонагревател|расширительн|"
        r"гидравлическ\w*\s+разделител|коробка\s|лоток\s|крышка\s|стойка\s|полка\s|полоса\s|профиль\s)",
        re.IGNORECASE,
    )
    _SUBROW_NAME_RE = re.compile(
        r"^(?:[∅ØФф\$]?\s*\d{2,3}\s*[xх×]\s*\d|(?:диаметром|ду|dn)\s*\d+|[-–—]\s*\d+\s*[xх×]\s*\d+)",
        re.IGNORECASE,
    )

    line_records: List[Dict[str, Any]] = []
    for ym, line_spans in vlines:
        line_spans.sort(key=lambda s: s[0])
        joined_line = " ".join(s[4] for s in line_spans).strip()
        row_map: Dict[str, str] = {c: "" for c in ordered_cols}
        for s in line_spans:
            cn = _assign_col(s[0])
            row_map[cn] = f"{row_map[cn]} {s[4]}".strip() if row_map[cn] else s[4].strip()

        pos_v = _normalize_cell(row_map.get("pos", ""))
        name_v = _normalize_cell(row_map.get("name", ""))
        mark_v = _normalize_cell(row_map.get("mark", ""))
        unit_v = _normalize_cell(row_map.get("unit", ""))
        qty_v = _normalize_cell(row_map.get("qty", ""))
        mass_v = _normalize_cell(row_map.get("mass", ""))

        # Second safety net for split superscript '2'/'3' landing in qty_v when unit_v == 'м'
        if unit_v.lower().rstrip(".") in ("м", "m") and qty_v:
            m_sup_q = re.match(r"^([23²³])\s+(\d+(?:[.,]\d+)?)$", qty_v)
            if m_sup_q:
                unit_v = f"м{_SUP_MAP[m_sup_q.group(1)]}"
                qty_v = m_sup_q.group(2)

        if unit_v.lower().rstrip(".") in ("wm", "um", "шт"):
            unit_v = "шт."

        line_records.append({
            "ym": ym,
            "joined": joined_line,
            "pos": pos_v,
            "name": name_v,
            "mark": mark_v,
            "unit": unit_v,
            "qty": qty_v,
            "mass": mass_v,
        })

    for l_idx, lr in enumerate(line_records):
        ym = lr["ym"]
        joined_line = lr["joined"]
        jlow = joined_line.lower()

        if ym > 640.0 and any(st in jlow for st in ("изм", "кол.уч", "разраб", "провер", "утверд", "н.контр", "формат а", "стадия", "листов")):
            break
        if any(st in jlow for st in ("оборудование и материалы в данном проекте являются базисными", "формат а3", "формат а4")):
            break

        if re.fullmatch(r"(?:\d\s+){5,9}\d", joined_line):
            continue

        pos_v = lr["pos"]
        name_v = lr["name"]
        mark_v = lr["mark"]
        unit_v = lr["unit"]
        qty_v = lr["qty"]
        mass_v = lr["mass"]

        # Skip standalone stray superscript line ('2' or '3' alone without name/mark)
        if not name_v and not mark_v and (qty_v in ("2", "3", "²", "³") or unit_v in ("2", "3", "²", "³")):
            exp_d = _SUP_MAP.get(qty_v or unit_v, "")
            if exp_d and parsed_rows and parsed_rows[-1][3].lower().rstrip(".") in ("м", "m"):
                parsed_rows[-1][3] = f"м{exp_d}"
            continue

        if not name_v and not mark_v and not qty_v:
            continue
        if pos_v and re.search(r"(?:изм|лист|кол\.|подп|дата)", pos_v, re.IGNORECASE):
            break

        # Detect sub-group headings (no qty, no unit, no pos — e.g. 'Демонтаж', 'Трубопроводы', 'Трубопроводная арматура')
        if not qty_v and not unit_v and not pos_v and name_v:
            nlow = name_v.lower()
            if "демонтаж" in nlow and len(name_v) <= 45:
                in_demontage = True
                current_group = "Демонтаж"
                in_kit_subitems = False
                pending_parent_name = ""
                pending_parent_mark = ""
                continue
            if any(k in nlow for k in ("в комплекте с", "поставляется комплектно", "в том числе:")):
                in_kit_subitems = True
                continue
            if len(name_v) <= 60 and not name_v.startswith("-") and any(
                k in nlow for k in (
                    "основное и вспомогательное", "нестандартное оборудование", "существующее оборудование",
                    "трубопроводная арматура", "трубопроводы", "опоры", "материалы", "арматура приборов",
                    "оборудование", "технологическое", "контрольно-измерительные", "элементы трубопроводов",
                    "уравнивание потенциалов", "тепловая изоляция", "крепление трубопроводов",
                    "сантехническое оборудование", "металлы и металлоизделия", "фланцы", "трубы",
                )
            ):
                if not in_demontage:
                    current_group = name_v
                in_kit_subitems = False
                pending_parent_name = ""
                pending_parent_mark = ""
                continue

        if name_v.startswith("-") and not pos_v and in_kit_subitems:
            continue
        if name_v.startswith("--") and not pos_v:
            continue

        has_numeric_qty = bool(re.search(r"\d", qty_v))
        is_sub_pos = bool(re.fullmatch(r"\d+\.\d+", pos_v))
        is_subrow_name = bool(_SUBROW_NAME_RE.match(name_v))

        if not has_numeric_qty:
            next_is_subrow = False
            for nxt in line_records[l_idx + 1:l_idx + 4]:
                if re.search(r"\d", nxt["qty"]):
                    if _SUBROW_NAME_RE.match(nxt["name"]) or re.fullmatch(r"\d+\.\d+", nxt["pos"]):
                        next_is_subrow = True
                    break
            starts_new_heading = bool(
                (name_v and _NEW_ITEM_START_RE.match(name_v))
                or (pos_v and next_is_subrow)
                or (not pending_parent_name and next_is_subrow and name_v and name_v[0].isupper())
            )
            if starts_new_heading:
                pending_parent_name = name_v
                pending_parent_mark = mark_v
                in_kit_subitems = False
                continue
            if pending_parent_name:
                if name_v:
                    pending_parent_name = f"{pending_parent_name} {name_v}".strip()
                if mark_v and mark_v not in pending_parent_mark:
                    pending_parent_mark = f"{pending_parent_mark} {mark_v}".strip()
                continue
            if pos_v:
                pending_parent_name = name_v
                pending_parent_mark = mark_v
                continue
            if parsed_rows:
                prev = parsed_rows[-1]
                if name_v:
                    prev[1] = f"{prev[1]} {name_v}".strip()
                if mark_v and mark_v not in prev[2]:
                    prev[2] = f"{prev[2]} {mark_v}".strip()
                if not prev[3] and unit_v:
                    prev[3] = unit_v
                if not prev[5] and mass_v:
                    prev[5] = mass_v
            continue

        in_kit_subitems = False
        if pending_parent_name:
            if is_subrow_name or is_sub_pos:
                name_v = f"{pending_parent_name} {name_v}".strip()
                if not mark_v and pending_parent_mark:
                    mark_v = pending_parent_mark
            else:
                if name_v and not _NEW_ITEM_START_RE.match(name_v):
                    name_v = f"{pending_parent_name} {name_v}".strip()
                elif not name_v:
                    name_v = pending_parent_name
                if not mark_v and pending_parent_mark:
                    mark_v = pending_parent_mark
                pending_parent_name = ""
                pending_parent_mark = ""
        else:
            if not pos_v and parsed_rows and re.match(r"^[∅ØФф\$]?\s*\d{2,3}\s*[xх×]\s*\d", name_v):
                prev_base = parsed_rows[-1][1]
                pipe_pfx = re.split(r"[∅ØФф\$]\s*\d", prev_base)[0].strip()
                if len(pipe_pfx) >= 8:
                    name_v = f"{pipe_pfx} {name_v}"
            elif not pos_v and parsed_rows and re.match(r"^(?:диаметром|ду|dn)\s*\d", name_v, re.IGNORECASE):
                prev_base = parsed_rows[-1][1]
                base_pfx = re.split(r"(?:диаметром|ду|dn)\s*\d", prev_base, flags=re.IGNORECASE)[0].strip()
                if len(base_pfx) >= 8:
                    name_v = f"{base_pfx} {name_v}"
            elif not pos_v and not name_v and mark_v and parsed_rows:
                name_v = parsed_rows[-1][1]

        grp_tag = "Демонтаж" if in_demontage else (current_group or "Основное")
        parsed_rows.append([pos_v, name_v, mark_v, unit_v, qty_v, mass_v, grp_tag])

    # Keep only rows that have a non-empty name and numeric quantity
    def _is_sane_spec_row(r: List[str]) -> bool:
        if len(r[1]) < 3 or not re.search(r"\d", r[4]):
            return False
        u_low = (r[3] or "").lower().strip().rstrip(".")
        if u_low in ("шт", "компл", "к-т", "комплект", ""):
            m_big = re.fullmatch(r"\d{5,}", (r[4] or "").replace(" ", "").strip())
            if m_big:
                return False
        return True

    valid_rows = [r for r in parsed_rows if _is_sane_spec_row(r)]
    if not valid_rows:
        return None

    return ExtractedTable(
        source_file=file_name,
        location=f"{location}, Спецификация (ГОСТ 21.110)",
        headers=std_headers,
        rows=valid_rows,
        role="SPEC",
    )


def _extract_demontage_vor_from_spans(
    spans: List[Tuple[float, float, float, float, str]],
    file_name: str,
    location: str,
    section_hint: str,
) -> Optional[ExtractedTable]:
    """Coordinate-aware extractor for 'Ведомость объемов работ / Демонтажные работы' on general-data CAD sheets."""
    if not spans or section_hint in NON_SPEC_SECTIONS:
        return None

    anchor = None
    for s in sorted(spans, key=lambda it: (it[1], it[0])):
        if re.search(r"ведомость\s+об[ъьёе]?[её]мов\s+работ", s[4], re.IGNORECASE):
            anchor = s
            break
    if anchor is None:
        return None

    # Isolate the ВОР box horizontally around its title and vertically below it
    box_min_x = max(0.0, anchor[0] - 260.0)
    box_max_x = anchor[2] + 420.0
    box_min_y = anchor[3] - 2.0
    box_max_y = anchor[3] + 320.0

    box_spans = [
        s for s in spans
        if box_min_x <= s[0] <= box_max_x and box_min_y <= s[1] <= box_max_y
    ]
    if not box_spans:
        return None

    box_spans.sort(key=lambda s: (s[1], s[0]))
    vlines: List[Tuple[float, List[Tuple[float, float, float, float, str]]]] = []
    for s in box_spans:
        ym = (s[1] + s[3]) * 0.5
        if vlines and abs(ym - vlines[-1][0]) <= 8.0:
            vlines[-1][1].append(s)
        else:
            vlines.append((ym, [s]))

    rows: List[List[str]] = []
    in_demontage = False
    for ym, lsp in vlines:
        lsp.sort(key=lambda s: s[0])
        line_txt = " ".join(s[4] for s in lsp).strip()
        low = line_txt.lower()
        if any(st in low for st in ("ведомость чертежей", "основные показатели", "общие указания", "условные обозначения", "ведомость ссылочных", "изм. кол")):
            break
        if "демонтажные работы" in low or "демонтаж" in low:
            in_demontage = True
        if low in ("демонтажные работы", "наименование", "наименование работ", "количество", "в1", "в1, т3", "к3"):
            continue
        if any(hdr in low for hdr in ("наименование работ", "материалы, подлежа", "повторному ис")):
            continue

        if not in_demontage and "демонтаж" not in low:
            continue

        # Parse item + optional unit + qty
        m_qty = re.search(r"(?:^|\s)(\d+(?:[.,]\d+)?)\s*(?:$|шт\.?|м\.?|м2|м3|компл\.?|склад)", line_txt, re.IGNORECASE)
        u_m = re.search(r"\b(шт\.?|м2|м3|м\.?|компл\.?)\b", line_txt, re.IGNORECASE)
        if m_qty:
            q_str = m_qty.group(1).replace(",", ".")
            u_str = u_m.group(1) if u_m else "шт."
            clean_nm = re.sub(r"\b(?:склад|металлолом)\b", "", line_txt, flags=re.IGNORECASE)
            clean_nm = clean_nm[:m_qty.start()].strip(" ,;:-") if m_qty.start() > 5 else clean_nm
            clean_nm = re.sub(r"\b(?:шт\.?|м\.?)\s*$", "", clean_nm, flags=re.IGNORECASE).strip(" ,;:-")
            if len(clean_nm) >= 5:
                if not clean_nm.lower().startswith("демонтаж"):
                    clean_nm = f"Демонтаж: {clean_nm}"
                rows.append(["", clean_nm, "", u_str, q_str, "", "Демонтаж ВОР"])
        elif re.match(r"^демонтаж\s+\S+", low):
            # Demontage item whose qty cell was missing or merged (assume 1 шт / 1 компл)
            u_str = u_m.group(1) if u_m else "шт."
            clean_nm = re.sub(r"\b(?:шт\.?|м\.?)\s*$", "", line_txt, flags=re.IGNORECASE).strip(" ,;:-")
            if len(clean_nm) >= 8:
                rows.append(["", clean_nm, "", u_str, "1", "", "Демонтаж ВОР"])
        elif rows and len(line_txt) <= 45 and not any(k in low for k in ("примечан", "кол.", "склад")):
            # Continuation line like 'размером 800х1700'
            rows[-1][1] = f"{rows[-1][1]} {line_txt}".strip()

    if not rows:
        return None
    return ExtractedTable(
        source_file=file_name,
        location=f"{location}, ВОР (Демонтаж)",
        headers=["Позиция", "Наименование", "Тип, марка", "Ед. изм.", "Кол-во", "Масса", "Раздел спецификации"],
        rows=rows,
        role="DEMONTAGE_VOR",
    )


def _extract_demontage_vor_from_text(text: str, file_name: str, location: str, section_hint: str) -> Optional[ExtractedTable]:
    """Fallback text-only ВОР extractor when coordinates are unavailable."""
    if section_hint in NON_SPEC_SECTIONS:
        return None
    if not re.search(r"(?:ведомость\s+об[ъьёе]?[её]мов\s+работ|демонтажные\s+работы)", text, re.IGNORECASE):
        return None
    rows: List[List[str]] = []
    for ln in text.splitlines():
        s = ln.strip()
        m = re.search(r"^(демонтаж[^\n]{4,80}?)\s+(шт\.?|м\.?|м2|м3)?\s*(\d+(?:[.,]\d+)?)$", s, re.IGNORECASE)
        if m:
            rows.append(["", m.group(1).strip(" ,;:-"), "", m.group(2) or "шт.", m.group(3).replace(",", "."), "", "Демонтаж ВОР"])
    if not rows:
        return None
    return ExtractedTable(
        source_file=file_name,
        location=f"{location}, ВОР (Демонтаж)",
        headers=["Позиция", "Наименование", "Тип, марка", "Ед. изм.", "Кол-во", "Масса", "Раздел спецификации"],
        rows=rows,
        role="DEMONTAGE_VOR",
    )


def _extract_tables_from_words_xy(
    words: List[Tuple[Any, ...]],
    file_name: str,
    location: str,
    section_hint: str = "",
) -> List[ExtractedTable]:
    """Fast X/Y coordinate-based table extractor for CAD PDF sheets (works even on A2/A3x3/A1)."""
    if not words or len(words) < 12:
        return []
    if section_hint in NON_SPEC_SECTIONS:
        return []

    # Group words into visual rows by vertical midpoint (tolerance 5.5 pt)
    sorted_w = sorted(words, key=lambda w: ((float(w[1]) + float(w[3])) * 0.5, float(w[0])))
    visual_rows: List[Tuple[float, List[Tuple[float, float, str]]]] = []
    for w in sorted_w:
        x0, y0, x1, y1, txt = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4]).strip()
        if not txt:
            continue
        ymid = (y0 + y1) * 0.5
        if visual_rows and abs(ymid - visual_rows[-1][0]) <= 5.5:
            visual_rows[-1][1].append((x0, x1, txt))
        else:
            visual_rows.append((ymid, [(x0, x1, txt)]))

    # Merge adjacent words on each row into cells when horizontal gap <= 9 pt
    row_cells: List[Tuple[float, List[Tuple[float, float, str]]]] = []
    for ymid, items in visual_rows:
        items.sort(key=lambda it: it[0])
        cells: List[Tuple[float, float, str]] = []
        for x0, x1, txt in items:
            if cells and (x0 - cells[-1][1]) <= 9.0:
                px0, _, ptxt = cells[-1]
                cells[-1] = (px0, max(cells[-1][1], x1), f"{ptxt} {txt}")
            else:
                cells.append((x0, x1, txt))
        row_cells.append((ymid, cells))

    tables: List[ExtractedTable] = []
    used_until = -1
    t_counter = 0

    for idx, (ymid, cells) in enumerate(row_cells):
        if idx <= used_until or len(cells) < 3 or len(cells) > 12:
            continue
        joined_low = " ".join(c[2].lower() for c in cells)
        if any(sk in joined_low for sk in _TBL_STOP_KEYWORDS):
            continue
        kw_hits = sum(1 for kw in _TBL_HEADER_KEYWORDS if kw in joined_low)
        if kw_hits < 2:
            continue

        # Header found — compute column x-centers/intervals
        col_bounds: List[Tuple[float, float]] = []
        for c_i, (cx0, cx1, _) in enumerate(cells):
            left = cx0 - 14.0 if c_i == 0 else (cells[c_i - 1][1] + cx0) * 0.5
            right = cx1 + 45.0 if c_i == len(cells) - 1 else (cx1 + cells[c_i + 1][0]) * 0.5
            col_bounds.append((left, right))

        table_min_x = col_bounds[0][0] - 10.0
        table_max_x = col_bounds[-1][1] + 20.0
        headers = [_normalize_cell(c[2]) for c in cells]
        body_rows: List[List[str]] = []
        prev_y = ymid

        for j in range(idx + 1, min(len(row_cells), idx + 85)):
            ry, rcells = row_cells[j]
            if (ry - prev_y) > 42.0:
                break
            in_span = [c for c in rcells if c[0] >= table_min_x and c[0] <= table_max_x]
            if not in_span:
                continue
            r_low = " ".join(c[2].lower() for c in in_span)
            if any(sk in r_low for sk in _TBL_STOP_KEYWORDS):
                break
            if len(in_span) >= 3 and sum(1 for kw in _TBL_HEADER_KEYWORDS if kw in r_low) >= 3:
                break

            row_arr = [""] * len(headers)
            for cx0, cx1, ctxt in in_span:
                cmid = (cx0 + cx1) * 0.5
                best_col = 0
                best_dist = 1e9
                for col_i, (bl, br) in enumerate(col_bounds):
                    if bl <= cmid <= br:
                        best_col = col_i
                        best_dist = 0.0
                        break
                    dist = min(abs(cmid - bl), abs(cmid - br))
                    if dist < best_dist:
                        best_dist = dist
                        best_col = col_i
                if row_arr[best_col]:
                    row_arr[best_col] = f"{row_arr[best_col]} {_normalize_cell(ctxt)}"
                else:
                    row_arr[best_col] = _normalize_cell(ctxt)

            if sum(1 for v in row_arr if v) >= 2:
                body_rows.append(row_arr)
                prev_y = ry
                used_until = j

        if len(body_rows) >= 2:
            t_counter += 1
            role = classify_table_role(headers, body_rows, file_name, section_hint=section_hint)
            tables.append(
                ExtractedTable(
                    source_file=file_name,
                    location=f"{location}, Табл. {t_counter} (CAD)",
                    headers=headers,
                    rows=body_rows,
                    role=role,
                )
            )
    return tables


def _sort_blocks_xycut(
    boxes: List[Tuple[float, float, float, float, str]],
    min_gap_y: float = 8.0,
    min_gap_x: float = 14.0,
    depth: int = 0,
) -> List[Tuple[float, float, float, float, str]]:
    """Simplified XY-Cut++ reading-order sorter (inspired by OpenDataLoader PDF XYCutPlusPlusSorter).

    Separates multi-column text blocks (e.g. 2-3 columns of general notes on AutoCAD sheets A3-A0
    or 2-column explanatory notes) along empty vertical/horizontal corridors while keeping wide
    cross-column headings in their natural top-to-bottom position.
    """
    if len(boxes) <= 1 or depth >= 8:
        return sorted(boxes, key=lambda b: (round(b[1] / 6.0), b[0]))

    rx0 = min(b[0] for b in boxes)
    rx1 = max(b[2] for b in boxes)
    rw = max(rx1 - rx0, 1.0)

    # 1. Check horizontal corridor (separates full-width titles/banners from column regions below)
    by_y = sorted(boxes, key=lambda b: (b[1], b[0]))
    best_y_gap = 0.0
    best_y_idx = -1
    cur_max_y = by_y[0][3]
    for i in range(1, len(by_y)):
        gap = by_y[i][1] - cur_max_y
        if gap >= min_gap_y and gap > best_y_gap:
            best_y_gap = gap
            best_y_idx = i
        if by_y[i][3] > cur_max_y:
            cur_max_y = by_y[i][3]

    # 2. Check vertical corridor (columns side-by-side)
    by_x = sorted(boxes, key=lambda b: (b[0], b[1]))
    eff_gap_x = max(min_gap_x, rw * 0.025)
    best_x_gap = 0.0
    best_x_idx = -1
    cur_max_x = by_x[0][2]
    for i in range(1, len(by_x)):
        gap = by_x[i][0] - cur_max_x
        if gap >= eff_gap_x and gap > best_x_gap:
            best_x_gap = gap
            best_x_idx = i
        if by_x[i][2] > cur_max_x:
            cur_max_x = by_x[i][2]

    if best_x_idx > 0:
        left_part = by_x[:best_x_idx]
        right_part = by_x[best_x_idx:]
        if len(left_part) >= 2 and len(right_part) >= 2:
            if best_y_idx > 0 and best_y_gap >= max(24.0, best_x_gap * 1.35):
                return (
                    _sort_blocks_xycut(by_y[:best_y_idx], min_gap_y, min_gap_x, depth + 1)
                    + _sort_blocks_xycut(by_y[best_y_idx:], min_gap_y, min_gap_x, depth + 1)
                )
            return (
                _sort_blocks_xycut(left_part, min_gap_y, min_gap_x, depth + 1)
                + _sort_blocks_xycut(right_part, min_gap_y, min_gap_x, depth + 1)
            )

    if best_y_idx > 0:
        return (
            _sort_blocks_xycut(by_y[:best_y_idx], min_gap_y, min_gap_x, depth + 1)
            + _sort_blocks_xycut(by_y[best_y_idx:], min_gap_y, min_gap_x, depth + 1)
        )

    # 3. Pre-mask wide cross-layout elements (width >= 70% of region) and retry vertical split
    wide = [b for b in boxes if (b[2] - b[0]) >= 0.70 * rw]
    narrow = [b for b in boxes if (b[2] - b[0]) < 0.70 * rw]
    if wide and len(narrow) >= 4:
        narrow_sorted = _sort_blocks_xycut(narrow, min_gap_y, min_gap_x, depth + 1)
        wide_sorted = sorted(wide, key=lambda b: (b[1], b[0]))
        out: List[Tuple[float, float, float, float, str]] = []
        wi = 0
        for nb in narrow_sorted:
            while wi < len(wide_sorted) and wide_sorted[wi][1] <= nb[1]:
                out.append(wide_sorted[wi])
                wi += 1
            out.append(nb)
        while wi < len(wide_sorted):
            out.append(wide_sorted[wi])
            wi += 1
        return out

    return sorted(boxes, key=lambda b: (round(b[1] / 6.0), b[0]))


def _dehyphenate_extracted_text(text: str) -> str:
    """Safely rejoins Russian words split across line breaks with a hyphen (e.g. 'энер-\nгоэффективные' -> 'энергоэффективные').

    Never merges digits or uppercase marks/ciphers (preserves 'ГОСТ 379-\n2015', '01ПР-08/26-\nАС', 'TRV-3-\n50-40')
    and keeps genuine inline compound hyphens ('дизель-генератор', '1-я') untouched.
    """
    if not text:
        return ""
    s = text.replace("\u00ad", "")
    # Join Russian word fragments broken at end-of-line: Cyrillic (>=2 chars) + hyphen + newline + lowercase Cyrillic (>=2 chars)
    s = re.sub(r"([А-ЯЁа-яё]{2,})[ \t]*[-‐‑][ \t]*\r?\n[ \t]*([а-яё]{2,})", r"\1\2", s)
    return s


def _get_pymupdf_text_flags(pymupdf_mod: Any) -> Optional[int]:
    if pymupdf_mod is None:
        return None
    base_f = getattr(pymupdf_mod, "TEXTFLAGS_TEXT", None)
    dehyph_f = getattr(pymupdf_mod, "TEXT_DEHYPHENATE", None)
    if isinstance(base_f, int) and isinstance(dehyph_f, int):
        return base_f | dehyph_f
    if isinstance(dehyph_f, int):
        return dehyph_f
    return None


def _extract_page_text_with_xycut(page: Any, is_cad_sheet: bool, pymupdf_mod: Any = None) -> str:
    """Extracts page text with PyMuPDF TEXT_DEHYPHENATE and XY-Cut++ for multi-column layouts."""
    text_flags = _get_pymupdf_text_flags(pymupdf_mod)
    raw_text = ""
    if text_flags is not None:
        try:
            raw_text = (page.get_text("text", sort=True, flags=text_flags) or "").strip()
        except TypeError:
            raw_text = ""
    if not raw_text:
        try:
            raw_text = (page.get_text("text", sort=True) or "").strip()
        except TypeError:
            raw_text = (page.get_text("text") or "").strip()

    raw_text = _dehyphenate_extracted_text(raw_text)
    if len(raw_text) < 120:
        return raw_text

    try:
        if text_flags is not None:
            try:
                raw_blocks = page.get_text("blocks", flags=text_flags) or []
            except TypeError:
                raw_blocks = page.get_text("blocks") or []
        else:
            raw_blocks = page.get_text("blocks") or []
    except Exception:
        return raw_text

    text_boxes: List[Tuple[float, float, float, float, str]] = []
    pw = max(float(page.rect.width), 1.0)
    for blk in raw_blocks:
        if len(blk) < 5:
            continue
        if len(blk) >= 7 and blk[6] != 0:
            continue
        btxt = _dehyphenate_extracted_text(str(blk[4] or "").strip())
        if not btxt:
            continue
        bx0, by0, bx1, by1 = float(blk[0]), float(blk[1]), float(blk[2]), float(blk[3])
        if bx1 > bx0 and by1 > by0:
            text_boxes.append((bx0, by0, bx1, by1, btxt))

    if len(text_boxes) < 4:
        return raw_text

    mid_x = pw * 0.5
    left_prose = [b for b in text_boxes if b[2] < mid_x - 8.0 and len(b[4]) >= 30]
    right_prose = [b for b in text_boxes if b[0] > mid_x + 8.0 and len(b[4]) >= 30]
    if len(left_prose) >= 2 and len(right_prose) >= 2:
        l_top, l_bot = min(b[1] for b in left_prose), max(b[3] for b in left_prose)
        r_top, r_bot = min(b[1] for b in right_prose), max(b[3] for b in right_prose)
        overlap_y = min(l_bot, r_bot) - max(l_top, r_top)
        if overlap_y >= 40.0:
            ordered = _sort_blocks_xycut(text_boxes, min_gap_y=8.0, min_gap_x=16.0 if is_cad_sheet else 12.0)
            xy_text = _dehyphenate_extracted_text("\n".join(b[4] for b in ordered).strip())
            if len(xy_text) >= len(raw_text) * 0.85:
                return xy_text

    return raw_text


def _forward_fill_merged_cells(headers: List[str], rows: List[List[str]], role: str) -> List[List[str]]:
    """Forward-fills vertically merged group cells in SUMMARY tables (inspired by OpenDataLoader TableStructureNormalizer).

    Only fills non-numeric leftmost grouping columns (never touches №/Поз., totals, or SPEC tables).
    """
    if role != "SUMMARY" or len(rows) < 3 or len(headers) < 3:
        return rows
    ncols = len(headers)
    fill_cols: List[int] = []
    for ci in range(min(2, ncols - 1)):
        hl = (headers[ci] or "").lower()
        if any(k in hl for k in ("№", "поз", "номер", "кол", "площад", "масс", "объем", "объём", "мощн", "итого", "всего")):
            continue
        non_empty = [str(r[ci]).strip() for r in rows if ci < len(r) and str(r[ci]).strip()]
        if len(non_empty) >= 2 and sum(1 for v in non_empty if re.fullmatch(r"[\d.,\s\-–—]+", v)) / len(non_empty) < 0.35:
            fill_cols.append(ci)
    if not fill_cols:
        return rows

    out = [list(r) for r in rows]
    for ci in fill_cols:
        last_val = ""
        for r in out:
            if ci >= len(r):
                continue
            row_head = " ".join(str(c or "") for c in r[:3]).strip().lower()
            if re.search(r"^(?:итого|всего)\b", row_head):
                last_val = ""
                continue
            cur = str(r[ci] or "").strip()
            if cur:
                last_val = cur
            elif last_val and any(str(r[k] or "").strip() for k in range(ci + 1, len(r))):
                r[ci] = last_val
    return out


def _extract_table_page_num(location: str) -> Optional[int]:
    m = re.search(r"Стр\.?\s*(\d+)", location or "", re.IGNORECASE)
    return int(m.group(1)) if m else None


def _merge_multipage_tables(tables: List[ExtractedTable]) -> List[ExtractedTable]:
    """Merges multi-page SUMMARY tables across consecutive PDF pages (inspired by 1kuzz/pdfparser merge_tables).

    Preserves per-page granularity for SPEC tables (so 'На листе (стр. N)' jumps to the exact page),
    while uniting multi-page explications, load tables, and TEP schedules so CHK-TBL-SUM-MISMATCH
    verifies complete totals across pages.
    """
    if len(tables) < 2:
        return tables

    merged: List[ExtractedTable] = []
    for tbl in tables:
        if tbl.role == "SUMMARY":
            tbl.rows = _forward_fill_merged_cells(tbl.headers, tbl.rows, tbl.role)

        if not merged:
            merged.append(tbl)
            continue

        prev = merged[-1]
        can_merge = False
        add_rows: List[List[str]] = []
        if prev.role == "SUMMARY" and tbl.role == "SUMMARY" and prev.source_file == tbl.source_file:
            p_prev = _extract_table_page_num(prev.location)
            p_cur = _extract_table_page_num(tbl.location)
            if p_prev is not None and p_cur is not None and p_cur == p_prev + 1:
                if len(prev.headers) >= 3 and len(prev.headers) == len(tbl.headers):
                    h_prev = [re.sub(r"\s+", " ", (h or "").strip().lower()) for h in prev.headers]
                    h_cur = [re.sub(r"\s+", " ", (h or "").strip().lower()) for h in tbl.headers]
                    prev_last_head = " ".join(str(c or "") for c in (prev.rows[-1][:3] if prev.rows else [])).strip().lower()
                    prev_closed = bool(re.search(r"^(?:итого|всего)\b", prev_last_head))
                    if not prev_closed:
                        if h_prev == h_cur:
                            can_merge = True
                            add_rows = list(tbl.rows)
                        else:
                            hdr_joined = " ".join(h_cur)
                            looks_like_new_hdr = any(
                                k in hdr_joined for k in ("наименован", "показател", "обозначен", "ед. изм", "единица", "количеств", "экспликац")
                            )
                            if not looks_like_new_hdr and any(re.search(r"\d", c) for c in h_cur):
                                can_merge = True
                                add_rows = [list(tbl.headers)] + list(tbl.rows)

        if can_merge:
            prev.rows.extend(add_rows)
            p_start = _extract_table_page_num(prev.location)
            p_end = _extract_table_page_num(tbl.location)
            if p_start is not None and p_end is not None:
                prev.location = re.sub(
                    r"(Стр\.?\s*\d+)(?:[–\-]\d+)?",
                    f"Стр. {p_start}–{p_end}",
                    prev.location,
                    count=1,
                    flags=re.IGNORECASE,
                )
        else:
            merged.append(tbl)

    return merged


def _extract_pdf_with_pymupdf(path: Path, doc: ExtractedDocument) -> bool:
    if importlib.util.find_spec("pymupdf") is None:
        return False
    pymupdf = importlib.import_module("pymupdf")
    sec_hint = detect_section(doc.file_name)
    pdf = pymupdf.open(str(path))
    try:
        for idx, page in enumerate(pdf, start=1):
            w_pt = float(page.rect.width)
            h_pt = float(page.rect.height)
            max_dim_pt = max(w_pt, h_pt)
            is_cad_sheet = max_dim_pt > 900.0

            text = _extract_page_text_with_xycut(page, is_cad_sheet=is_cad_sheet, pymupdf_mod=pymupdf)

            has_large_raster = False
            page_area = max(w_pt * h_pt, 1.0)
            try:
                for img_info in page.get_image_info(xrefs=False):
                    bbox = img_info.get("bbox")
                    if bbox and len(bbox) == 4:
                        ia = abs((bbox[2] - bbox[0]) * (bbox[3] - bbox[1]))
                        if ia / page_area >= 0.45:
                            has_large_raster = True
                            break
            except Exception:
                pass

            drawings_count = 0
            if hasattr(page, "get_drawings"):
                try:
                    drawings_count = len(page.get_drawings())
                except Exception:
                    drawings_count = 0

            # Layer 2 (inline via PyMuPDF): AutoCAD SHX /Annots sorted by visual (y0, x0)
            annot_spans: List[Tuple[float, float, float, float, str]] = []
            try:
                for an in (page.annots() or []):
                    info = an.info or {}
                    c_txt = (info.get("content") or "").strip()
                    if c_txt:
                        rect = an.rect
                        lx0, rx1 = min(float(rect.x0), float(rect.x1)), max(float(rect.x0), float(rect.x1))
                        ty0, by1 = min(float(rect.y0), float(rect.y1)), max(float(rect.y0), float(rect.y1))
                        annot_spans.append((lx0, ty0, rx1, by1, c_txt))
            except Exception:
                pass

            was_empty = len(text) < 20 or _is_garbled_text(text)
            source_layer = "text"
            if annot_spans:
                annot_spans.sort(key=lambda x: (round(x[1] / 6.0), x[0]))
                base_low = text.lower()
                extra: List[str] = []
                seen_ann = set()
                for _, _, _, _, atxt in annot_spans:
                    alow = atxt.lower()
                    if alow in seen_ann:
                        continue
                    seen_ann.add(alow)
                    if not base_low or alow not in base_low:
                        extra.append(atxt)
                if extra:
                    joined_extra = "\n".join(extra)
                    text = (text + "\n" + joined_extra).strip() if (text and not _is_garbled_text(text)) else joined_extra
                    if was_empty and len(text) >= 20:
                        source_layer = "shx_annots"
                        doc.shx_recovered_count += 1

            logical = detect_printed_page_number(text, is_cad_sheet=is_cad_sheet)
            loc = format_pdf_page_label(idx, logical)

            needs_ocr = False
            needs_ocr_reason = ""
            if len(text) < 20:
                needs_ocr = True
                needs_ocr_reason = "текстовый слой отсутствует (скан или шрифты AutoCAD SHX в кривых)"
                source_layer = "empty"
            elif _is_garbled_text(text):
                needs_ocr = True
                needs_ocr_reason = "повреждённая кодировка шрифтов PDF (требуется OCR)"
            elif has_large_raster and len(text) < 220 and source_layer != "shx_annots":
                needs_ocr = True
                needs_ocr_reason = f"растровый скан поверх малого текста ({len(text)} симв.)"
            elif drawings_count > 1500 and _looks_like_stamp_only(text) and source_layer != "shx_annots":
                needs_ocr = True
                needs_ocr_reason = "чертёж AutoCAD (PDFSHX=0): прочитан только штамп"
            elif drawings_count >= 400 and len(text) < 85 and source_layer != "shx_annots":
                needs_ocr = True
                needs_ocr_reason = f"чертёж с текстом в кривых (мало текста: {len(text)} симв. при {drawings_count} линиях)"

            if needs_ocr:
                doc.unverified_pages.append(f"{doc.file_name} ({loc}): {needs_ocr_reason}")

            doc.pages_text.append((loc, text))
            doc.pages.append(
                PageRecord(
                    location=loc,
                    text=text,
                    page_physical=idx,
                    page_logical=logical,
                    source_layer=source_layer,
                    width_pt=w_pt,
                    height_pt=h_pt,
                    needs_ocr=needs_ocr,
                    needs_ocr_reason=needs_ocr_reason,
                )
            )

            # Table extraction (v0.8.0):
            # 1) Try ГОСТ 21.110 specification parser first (uses both text spans & AutoCAD /Annots!)
            # 2) Extract ВОР демонтажа if present
            # 3) Standard find_tables() / coordinate fallback on remaining sheets
            if len(text) >= 20 and not _is_garbled_text(text):
                gost_tbl: Optional[ExtractedTable] = None
                try:
                    page_spans: List[Tuple[float, float, float, float, str]] = list(annot_spans)
                    # Collect line-level spans from PyMuPDF text dict
                    tdict = page.get_text("dict") or {}
                    for blk in tdict.get("blocks", []):
                        for ln in blk.get("lines", []):
                            ltxt = "".join(sp.get("text", "") for sp in ln.get("spans", [])).strip()
                            if ltxt:
                                lb = ln.get("bbox")
                                if lb and len(lb) == 4:
                                    page_spans.append((float(lb[0]), float(lb[1]), float(lb[2]), float(lb[3]), ltxt))
                    gost_tbl = _extract_gost_spec_table_from_spans(page_spans, doc.file_name, loc, section_hint=sec_hint, page_w_pt=w_pt, page_h_pt=h_pt)
                    if gost_tbl is not None:
                        doc.tables.append(gost_tbl)
                except Exception:
                    gost_tbl = None

                vor_tbl = _extract_demontage_vor_from_spans(page_spans, doc.file_name, loc, section_hint=sec_hint) if 'page_spans' in locals() else None
                if vor_tbl is None:
                    vor_tbl = _extract_demontage_vor_from_text(text, doc.file_name, loc, section_hint=sec_hint)
                if vor_tbl is not None:
                    doc.tables.append(vor_tbl)

                if gost_tbl is None:
                    is_heavy_cad = (max_dim_pt > 1300.0) or (drawings_count > 2500)
                    found_count = 0
                    if not is_heavy_cad and hasattr(page, "find_tables"):
                        try:
                            tabs = page.find_tables()
                            for t_idx, tab in enumerate(tabs.tables, start=1):
                                raw_rows = tab.extract() or []
                                clean_rows = [
                                    [_normalize_cell(c) for c in row]
                                    for row in raw_rows
                                    if any(_normalize_cell(c) for c in row)
                                ]
                                if len(clean_rows) >= 2:
                                    headers = clean_rows[0]
                                    body = clean_rows[1:]
                                    role = classify_table_role(headers, body, doc.file_name, section_hint=sec_hint)
                                    doc.tables.append(
                                        ExtractedTable(
                                            source_file=doc.file_name,
                                            location=f"{loc}, Табл. {t_idx}",
                                            headers=headers,
                                            rows=body,
                                            role=role,
                                        )
                                    )
                                    found_count += 1
                        except Exception:
                            pass

                    if is_heavy_cad or found_count == 0:
                        try:
                            words = page.get_text("words") or []
                            cad_tables = _extract_tables_from_words_xy(words, doc.file_name, loc, section_hint=sec_hint)
                            doc.tables.extend(cad_tables)
                            if is_heavy_cad and not cad_tables:
                                doc.cad_notes.append(f"{doc.file_name} ({loc}): графический чертёж (текст проверен)")
                        except Exception:
                            pass
    finally:
        pdf.close()
    return True


def _extract_pdf_with_pypdfium2(path: Path, doc: ExtractedDocument) -> bool:
    if importlib.util.find_spec("pypdfium2") is None:
        return False
    pdfium = importlib.import_module("pypdfium2")
    pdf = pdfium.PdfDocument(str(path))
    try:
        for idx in range(1, len(pdf) + 1):
            page = pdf[idx - 1]
            w_pt, h_pt = page.get_size()
            is_cad_sheet = max(float(w_pt), float(h_pt)) > 900.0
            tp = page.get_textpage()
            try:
                text = _dehyphenate_extracted_text((tp.get_text_range() or "").strip())
            finally:
                tp.close()
                page.close()
            logical = detect_printed_page_number(text, is_cad_sheet=is_cad_sheet)
            loc = format_pdf_page_label(idx, logical)
            needs_ocr = len(text) < 20 or _is_garbled_text(text)
            reason = "повреждённая кодировка шрифтов PDF" if _is_garbled_text(text) else "текстовый слой отсутствует (скан или шрифты AutoCAD SHX в кривых)"
            if needs_ocr:
                doc.unverified_pages.append(f"{doc.file_name} ({loc}): {reason}")
            doc.pages_text.append((loc, text))
            doc.pages.append(
                PageRecord(
                    location=loc,
                    text=text,
                    page_physical=idx,
                    page_logical=logical,
                    source_layer="empty" if len(text) < 20 else "text",
                    width_pt=float(w_pt),
                    height_pt=float(h_pt),
                    needs_ocr=needs_ocr,
                    needs_ocr_reason=reason if needs_ocr else "",
                )
            )
    finally:
        pdf.close()
    return True


def _extract_pypdf_page_spans(page: Any) -> List[Tuple[float, float, float, float, str]]:
    """Extracts visual top-left (x0, y0, x1, y1, text) spans from a pypdf page (text + /Annots)."""
    w_pt = float(page.mediabox.width)
    h_pt = float(page.mediabox.height)
    rot = int(page.get("/Rotate") or 0) % 360
    spans: List[Tuple[float, float, float, float, str]] = []

    def _to_visual(x: float, y: float) -> Tuple[float, float]:
        if rot == 90:
            return (y, x)
        if rot == 270:
            return (h_pt - y, w_pt - x)
        if rot == 180:
            return (w_pt - x, y)
        return (x, h_pt - y)

    def _visitor(text: str, cm: List[float], tm: List[float], font_dict: Any, font_size: float) -> None:
        t = (text or "").strip()
        if not t:
            return
        try:
            m = _mul_mat2d([float(v) for v in tm], [float(v) for v in cm])
            vx, vy = _to_visual(m[4], m[5])
            scale_y = max(abs(float(m[3])), abs(float(m[1])), 0.01)
            raw_fs = abs(float(font_size or 10.0))
            fs = max(6.0, min(14.0, raw_fs * scale_y if raw_fs * scale_y >= 2.0 else 9.0))
            spans.append((vx, max(0.0, vy - fs), vx + len(t) * fs * 0.45, vy, t))
        except Exception:
            pass

    try:
        page.extract_text(visitor_text=_visitor)
    except Exception:
        pass

    try:
        for a in (page.get("/Annots") or []):
            try:
                obj = a.get_object()
                c = str(obj.get("/Contents") or "").strip()
                rect = obj.get("/Rect")
                if c and rect and len(rect) == 4:
                    rx0, ry0, rx1, ry1 = [float(v) for v in rect]
                    vx0, vy0 = _to_visual(min(rx0, rx1), max(ry0, ry1))
                    vx1, vy1 = _to_visual(max(rx0, rx1), min(ry0, ry1))
                    spans.append((min(vx0, vx1), min(vy0, vy1), max(vx0, vx1), max(vy0, vy1), c))
            except Exception:
                continue
    except Exception:
        pass
    return spans


def _extract_pdf_with_pypdf(path: Path, doc: ExtractedDocument) -> None:
    _raise_pypdf_limits()
    sec_hint = detect_section(doc.file_name)
    with open(path, "rb") as pdf_fh:
        reader = PdfReader(pdf_fh)
        for idx, page in enumerate(reader.pages, start=1):
            w_pt = float(page.mediabox.width)
            h_pt = float(page.mediabox.height)
            is_cad_sheet = max(w_pt, h_pt) > 900.0
            try:
                text = _dehyphenate_extracted_text((page.extract_text() or "").strip())
            except Exception:
                text = ""
            logical = detect_printed_page_number(text, is_cad_sheet=is_cad_sheet)
            loc = format_pdf_page_label(idx, logical)
            needs_ocr = len(text) < 20 or _is_garbled_text(text)
            reason = "повреждённая кодировка шрифтов PDF" if _is_garbled_text(text) else "текстовый слой отсутствует (скан или шрифты AutoCAD SHX в кривых)"
            if needs_ocr:
                doc.unverified_pages.append(f"{doc.file_name} ({loc}): {reason}")
            doc.pages_text.append((loc, text))
            doc.pages.append(
                PageRecord(
                    location=loc,
                    text=text,
                    page_physical=idx,
                    page_logical=logical,
                    source_layer="empty" if len(text) < 20 else "text",
                    width_pt=w_pt,
                    height_pt=h_pt,
                    needs_ocr=needs_ocr,
                    needs_ocr_reason=reason if needs_ocr else "",
                )
            )

            # Extract ГОСТ 21.110 spec tables & ВОР демонтажа via pypdf spans (including /Annots!)
            spans = _extract_pypdf_page_spans(page)
            if spans:
                gost_tbl = _extract_gost_spec_table_from_spans(spans, doc.file_name, loc, section_hint=sec_hint, page_w_pt=w_pt, page_h_pt=h_pt)
                if gost_tbl is not None:
                    doc.tables.append(gost_tbl)
            vor_tbl = _extract_demontage_vor_from_spans(spans, doc.file_name, loc, section_hint=sec_hint)
            if vor_tbl is None:
                vor_src = text or "\n".join(s[4] for s in spans)
                vor_tbl = _extract_demontage_vor_from_text(vor_src, doc.file_name, loc, section_hint=sec_hint)
            if vor_tbl is not None:
                doc.tables.append(vor_tbl)


def _remove_page_unverified(doc: ExtractedDocument, page_physical: int) -> None:
    """Removes the unreadable-page warning for a recovered PDF page."""
    marker_a = f"Стр. {page_physical} PDF"
    doc.unverified_pages = [
        u for u in doc.unverified_pages
        if marker_a not in u
    ]


def _extract_pdf_annotations_by_page(pdf_path: Path) -> List[List[str]]:
    """Extracts reading-order sorted text from PDF /Annots -> /Contents via pypdf."""
    _raise_pypdf_limits()
    per_page: List[List[str]] = []
    try:
        with open(pdf_path, "rb") as fh:
            reader = PdfReader(fh)
            for page in reader.pages:
                h_pt = float(page.mediabox.height)
                raw_items: List[Tuple[float, float, str]] = []
                try:
                    annots = page.get("/Annots") or []
                    for a in annots:
                        try:
                            obj = a.get_object()
                            c = obj.get("/Contents")
                            if c:
                                s = str(c).strip()
                                if not s:
                                    continue
                                rect = obj.get("/Rect")
                                if rect and len(rect) == 4:
                                    lx = min(float(rect[0]), float(rect[2]))
                                    ty = h_pt - max(float(rect[1]), float(rect[3]))
                                    raw_items.append((ty, lx, s))
                                else:
                                    raw_items.append((99999.0, 0.0, s))
                        except Exception:
                            continue
                except Exception:
                    pass
                raw_items.sort(key=lambda t: (round(t[0] / 8.0), t[1]))
                per_page.append([t[2] for t in raw_items])
    except Exception:
        return []
    return per_page


def _merge_pdf_shx_annotations(path: Path, doc: ExtractedDocument) -> None:
    """Layer 2 fallback via pypdf when PyMuPDF was not used for Layer 1."""
    annots_by_page = _extract_pdf_annotations_by_page(path)
    if not annots_by_page:
        return

    for i, annot_list in enumerate(annots_by_page):
        if not annot_list or i >= len(doc.pages):
            continue
        pg = doc.pages[i]
        was_empty = len(pg.text.strip()) < 20 or _is_garbled_text(pg.text)
        base_low = pg.text.lower()
        extra: List[str] = []
        seen = set()
        for txt in annot_list:
            low_t = txt.lower()
            if low_t in seen:
                continue
            seen.add(low_t)
            if not base_low or low_t not in base_low:
                extra.append(txt)
        if not extra:
            continue

        joined_extra = "\n".join(extra)
        merged = (pg.text + "\n" + joined_extra).strip() if (pg.text and not _is_garbled_text(pg.text)) else joined_extra
        pg.text = merged
        if was_empty and len(merged) >= 20:
            pg.source_layer = "shx_annots"
            pg.needs_ocr = False
            pg.needs_ocr_reason = ""
            doc.shx_recovered_count += 1
            _remove_page_unverified(doc, i + 1)

        if i < len(doc.pages_text):
            loc_i, _ = doc.pages_text[i]
            is_cad = max(pg.width_pt, pg.height_pt) > 900.0
            if was_empty and pg.page_logical is None:
                logical = detect_printed_page_number(merged, is_cad_sheet=is_cad)
                if logical is not None:
                    pg.page_logical = logical
                    loc_i = format_pdf_page_label(i + 1, logical)
                    pg.location = loc_i
            doc.pages_text[i] = (loc_i, merged)


def _compute_tile_grid(w_pt: float, h_pt: float) -> Tuple[int, int]:
    """Determines overlapping tile grid (cols, rows) for wide/large CAD sheets so OCR reads fine text."""
    cols = 1
    rows = 1
    if w_pt > 2100.0:
        cols = 3
    elif w_pt > 1300.0:
        cols = 2
    if h_pt > 2100.0:
        rows = 3
    elif h_pt > 1300.0:
        rows = 2
    return cols, rows


def _render_pdf_page_tiles(path: Path, page_index_0: int, dpi: int = 230) -> List[bytes]:
    """Renders a PDF page into 1 image (A4/A3) or overlapping high-res tiles (A2/A3x3/A1/A0)."""
    if importlib.util.find_spec("pymupdf") is not None:
        pymupdf = importlib.import_module("pymupdf")
        pdf = pymupdf.open(str(path))
        try:
            page = pdf[page_index_0]
            rect = page.rect
            w_pt, h_pt = float(rect.width), float(rect.height)
            cols, rows = _compute_tile_grid(w_pt, h_pt)
            tiles: List[bytes] = []

            if cols == 1 and rows == 1:
                eff_dpi = min(dpi, int(2800.0 * 72.0 / max(w_pt, h_pt, 1.0)))
                eff_dpi = max(160, eff_dpi)
                pix = page.get_pixmap(dpi=eff_dpi, alpha=False)
                tiles.append(pix.tobytes("png"))
                return tiles

            overlap_x = (w_pt / cols) * 0.08
            overlap_y = (h_pt / rows) * 0.08
            for r_i in range(rows):
                y0 = max(rect.y0, rect.y0 + r_i * (h_pt / rows) - (overlap_y if r_i > 0 else 0.0))
                y1 = min(rect.y1, rect.y0 + (r_i + 1) * (h_pt / rows) + (overlap_y if r_i < rows - 1 else 0.0))
                for c_i in range(cols):
                    x0 = max(rect.x0, rect.x0 + c_i * (w_pt / cols) - (overlap_x if c_i > 0 else 0.0))
                    x1 = min(rect.x1, rect.x0 + (c_i + 1) * (w_pt / cols) + (overlap_x if c_i < cols - 1 else 0.0))
                    clip = pymupdf.Rect(x0, y0, x1, y1)
                    tile_max = max(float(clip.width), float(clip.height), 1.0)
                    eff_dpi = min(dpi, int(2600.0 * 72.0 / tile_max))
                    eff_dpi = max(170, eff_dpi)
                    pix = page.get_pixmap(dpi=eff_dpi, clip=clip, alpha=False)
                    tiles.append(pix.tobytes("png"))
            return tiles
        finally:
            pdf.close()

    if importlib.util.find_spec("pypdfium2") is not None:
        pdfium = importlib.import_module("pypdfium2")
        pdf = pdfium.PdfDocument(str(path))
        try:
            page = pdf[page_index_0]
            w_pt, h_pt = page.get_size()
            w_pt, h_pt = float(w_pt), float(h_pt)
            cols, rows = _compute_tile_grid(w_pt, h_pt)
            max_dim = max(w_pt, h_pt, 1.0)
            target_px = 3800.0 if (cols > 1 or rows > 1) else 2600.0
            eff_dpi = max(150, min(dpi, int(target_px * 72.0 / max_dim)))
            bmp = page.render(scale=eff_dpi / 72.0)
            try:
                pil_img = bmp.to_pil()
                if cols == 1 and rows == 1:
                    buf = io.BytesIO()
                    pil_img.save(buf, format="PNG")
                    return [buf.getvalue()]
                iw, ih = pil_img.size
                ox, oy = int((iw / cols) * 0.08), int((ih / rows) * 0.08)
                tiles = []
                for r_i in range(rows):
                    y0 = max(0, int(r_i * ih / rows) - (oy if r_i > 0 else 0))
                    y1 = min(ih, int((r_i + 1) * ih / rows) + (oy if r_i < rows - 1 else 0))
                    for c_i in range(cols):
                        x0 = max(0, int(c_i * iw / cols) - (ox if c_i > 0 else 0))
                        x1 = min(iw, int((c_i + 1) * iw / cols) + (ox if c_i < cols - 1 else 0))
                        crop = pil_img.crop((x0, y0, x1, y1))
                        buf = io.BytesIO()
                        crop.save(buf, format="PNG")
                        tiles.append(buf.getvalue())
                return tiles
            finally:
                bmp.close()
                page.close()
        finally:
            pdf.close()

    return []


def _render_pdf_page_png_bytes(path: Path, page_index_0: int, dpi: int = 220) -> Optional[bytes]:
    tiles = _render_pdf_page_tiles(path, page_index_0, dpi=dpi)
    return tiles[0] if tiles else None


def _parse_rapidocr_output(ocr_out: Any) -> str:
    """Normalizes output from rapidocr_onnxruntime v1 (tuple) and rapidocr v2/v3 (object), sorted by Y/X."""
    if ocr_out is None:
        return ""
    if hasattr(ocr_out, "txts") and ocr_out.txts:
        boxes = getattr(ocr_out, "boxes", None)
        if boxes is not None and len(boxes) == len(ocr_out.txts):
            items = []
            for box, txt in zip(boxes, ocr_out.txts):
                t = str(txt).strip()
                if not t:
                    continue
                try:
                    y0 = float(box[0][1])
                    x0 = float(box[0][0])
                except Exception:
                    y0, x0 = 0.0, 0.0
                items.append((y0, x0, t))
            items.sort(key=lambda it: (round(it[0] / 14.0), it[1]))
            return "\n".join(it[2] for it in items)
        return "\n".join(str(t).strip() for t in ocr_out.txts if str(t).strip())

    result_list = ocr_out[0] if isinstance(ocr_out, tuple) and len(ocr_out) >= 1 else ocr_out
    if isinstance(result_list, list):
        items_v1: List[Tuple[float, float, str]] = []
        plain_lines: List[str] = []
        for item in result_list:
            if isinstance(item, (list, tuple)) and len(item) >= 2:
                txt = str(item[1]).strip()
                if not txt:
                    continue
                box = item[0]
                if box is not None and isinstance(box, (list, tuple)) and len(box) >= 1:
                    try:
                        y0 = float(box[0][1])
                        x0 = float(box[0][0])
                        items_v1.append((y0, x0, txt))
                        continue
                    except Exception:
                        pass
                plain_lines.append(txt)
            elif isinstance(item, str) and item.strip():
                plain_lines.append(item.strip())
        if items_v1:
            items_v1.sort(key=lambda it: (round(it[0] / 14.0), it[1]))
            return "\n".join([it[2] for it in items_v1] + plain_lines)
        return "\n".join(plain_lines)
    return ""


def _merge_tile_ocr_texts(tile_texts: List[str]) -> str:
    """Merges OCR lines from overlapping tiles while deduplicating exact seam duplicates."""
    seen = set()
    out_lines: List[str] = []
    for txt in tile_texts:
        for ln in (txt or "").splitlines():
            clean = ln.strip()
            if not clean:
                continue
            key = re.sub(r"\s+", " ", clean.lower())
            if len(key) >= 4 and key in seen:
                continue
            seen.add(key)
            out_lines.append(clean)
    return "\n".join(out_lines)


def _evaluate_ocr_text_quality(text: str) -> float:
    """Scores OCR output quality for Russian engineering documents (inspired by 1kuzz/pdfparser evaluate_text_quality)."""
    s = (text or "").strip()
    if not s:
        return 0.0
    cyr = sum(1 for ch in s if ("\u0410" <= ch <= "\u044f") or ch in "Ёё")
    digits = sum(1 for ch in s if ch.isdigit())
    lat = sum(1 for ch in s if ("A" <= ch <= "Z") or ("a" <= ch <= "z"))
    alnum = cyr + digits + lat
    non_ws = sum(1 for ch in s if not ch.isspace())
    if non_ws == 0:
        return 0.0
    garbage = sum(1 for ch in s if ch in "\ufffd|~`^" or (ord(ch) < 32 and ch not in "\n\r\t"))
    words_ok = len(re.findall(r"[А-ЯЁа-яёA-Za-z0-9]{3,}", s))
    purity = alnum / max(non_ws, 1)
    return float(cyr * 1.3 + digits * 0.9 + lat * 0.6 + words_ok * 2.5 - garbage * 6.0) * (0.4 + 0.6 * purity)


def _clean_blue_stamps_png(png_bytes: bytes) -> Optional[bytes]:
    """Removes blue/purple round office stamps from a scan tile using Pillow + numpy (zero OpenCV dependency).

    Returns cleaned PNG bytes ONLY when noticeable blue/purple stamp ink is detected (>= 0.08% of pixels),
    otherwise returns None so clean scans incur zero extra OCR passes.
    """
    if not png_bytes or len(png_bytes) < 64:
        return None
    try:
        import io
        import numpy as np
        from PIL import Image

        img = Image.open(io.BytesIO(png_bytes)).convert("RGB")
        arr = np.array(img)
        r = arr[:, :, 0].astype(np.int16)
        g = arr[:, :, 1].astype(np.int16)
        b = arr[:, :, 2].astype(np.int16)

        blue_mask = (b > 95) & ((b - r) > 28) & ((b - g) > 10)
        purple_mask = (b > 105) & (r > 70) & ((b - g) > 26) & ((r - g) > 16)
        mask = blue_mask | purple_mask
        frac = float(mask.mean())
        if frac < 0.0008 or frac > 0.35:
            return None

        cleaned = arr.copy()
        cleaned[mask] = 255
        out_buf = io.BytesIO()
        Image.fromarray(cleaned).save(out_buf, format="PNG")
        return out_buf.getvalue()
    except Exception:
        return None


def _preprocess_scan_contrast_png(png_bytes: bytes) -> Optional[bytes]:
    """Produces a high-contrast sharpened grayscale scan copy (Pillow + numpy) for faint/low-contrast scans."""
    if not png_bytes or len(png_bytes) < 64:
        return None
    try:
        import io
        import numpy as np
        from PIL import Image, ImageFilter, ImageOps

        img = Image.open(io.BytesIO(png_bytes)).convert("L")
        img = ImageOps.autocontrast(img, cutoff=1)
        img = img.filter(ImageFilter.SHARPEN)
        arr = np.array(img)
        arr = np.where(arr > 205, 255, arr).astype(np.uint8)
        out_buf = io.BytesIO()
        Image.fromarray(arr).convert("RGB").save(out_buf, format="PNG")
        return out_buf.getvalue()
    except Exception:
        return None


def _apply_rapidocr_fallback(
    path: Path,
    doc: ExtractedDocument,
    ocr_engine: Any = None,
    progress_cb: Optional[Any] = None,
    cancel_event: Optional[threading.Event] = None,
) -> None:
    """Layer 3: optional offline RapidOCR strictly on PDF pages marked needs_ocr after Layer 1 + Layer 2."""
    target_indices = [
        i for i, p in enumerate(doc.pages)
        if p.needs_ocr or len(p.text.strip()) < 20 or _is_garbled_text(p.text)
    ]
    if not target_indices:
        return

    engine = ocr_engine
    if engine is None:
        engine, init_err = _get_rapidocr_engine()
        if engine is None:
            doc.unverified_pages.append(
                f"{doc.file_name}: OCR запрошен для {len(target_indices)} стр., но RapidOCR недоступен ({init_err})"
            )
            return

    rendered_any = False
    total_targets = len(target_indices)
    for ocr_idx, i in enumerate(target_indices, start=1):
        if cancel_event is not None and cancel_event.is_set():
            break
        if progress_cb is not None:
            progress_cb(ocr_idx - 1, total_targets, f"OCR стр. {i + 1} ({ocr_idx}/{total_targets})")

        tiles = _render_pdf_page_tiles(path, i, dpi=230)
        if not tiles:
            if not rendered_any and ocr_engine is None:
                doc.unverified_pages.append(
                    f"{doc.file_name}: OCR не выполнен — не найден рендерер PDF (установите pymupdf или pypdfium2)"
                )
                return
            if ocr_engine is not None:
                tiles = [b"mock-page-png"]
            else:
                continue
        rendered_any = True

        tile_texts: List[str] = []
        for t_idx, png_bytes in enumerate(tiles, start=1):
            if cancel_event is not None and cancel_event.is_set():
                break
            if len(tiles) > 1 and progress_cb is not None:
                progress_cb(
                    ocr_idx - 1 + (t_idx - 1) / len(tiles),
                    total_targets,
                    f"OCR стр. {i + 1} ({ocr_idx}/{total_targets}, зона {t_idx}/{len(tiles)})",
                )
            try:
                raw_res = engine(png_bytes)
                best_txt = _parse_rapidocr_output(raw_res).strip()
                best_score = _evaluate_ocr_text_quality(best_txt)

                # Pass 2 (only if blue/purple stamp ink is detected on this tile): strip stamp & re-OCR
                no_stamp_png = _clean_blue_stamps_png(png_bytes)
                if no_stamp_png is not None and not (cancel_event is not None and cancel_event.is_set()):
                    try:
                        ns_txt = _parse_rapidocr_output(engine(no_stamp_png)).strip()
                        ns_score = _evaluate_ocr_text_quality(ns_txt)
                        if ns_score > best_score * 1.04:
                            best_txt = ns_txt
                            best_score = ns_score
                    except Exception:
                        pass

                # Pass 3 (only if text quality is still poor on a faint/dirty scan): contrast-enhanced copy
                if best_score < 45.0 and not (cancel_event is not None and cancel_event.is_set()):
                    prep_png = _preprocess_scan_contrast_png(no_stamp_png or png_bytes)
                    if prep_png is not None:
                        try:
                            pr_txt = _parse_rapidocr_output(engine(prep_png)).strip()
                            pr_score = _evaluate_ocr_text_quality(pr_txt)
                            if pr_score > best_score * 1.05:
                                best_txt = pr_txt
                        except Exception:
                            pass

                if best_txt:
                    tile_texts.append(best_txt)
            except Exception:
                continue

        ocr_text = _dehyphenate_extracted_text(_merge_tile_ocr_texts(tile_texts).strip())
        pg = doc.pages[i]
        if len(ocr_text) >= 20:
            base_ok = pg.text.strip() if (pg.text and not _is_garbled_text(pg.text)) else ""
            merged = (base_ok + "\n" + ocr_text).strip() if base_ok else ocr_text
            pg.text = merged
            pg.source_layer = "ocr"
            pg.needs_ocr = False
            pg.needs_ocr_reason = ""
            doc.ocr_recovered_count += 1
            _remove_page_unverified(doc, i + 1)

            if i < len(doc.pages_text):
                loc_i, _ = doc.pages_text[i]
                is_cad = max(pg.width_pt, pg.height_pt) > 900.0
                if pg.page_logical is None:
                    logical = detect_printed_page_number(merged, is_cad_sheet=is_cad)
                    if logical is not None:
                        pg.page_logical = logical
                        loc_i = format_pdf_page_label(i + 1, logical)
                        pg.location = loc_i
                doc.pages_text[i] = (loc_i, merged)
        if progress_cb is not None:
            progress_cb(ocr_idx, total_targets, f"OCR стр. {i + 1} ({ocr_idx}/{total_targets})")


def _docx_elem_text_clean(elem: Any) -> str:
    """Extracts text from a Word XML element including oMath fractions while skipping mc:Fallback duplicates."""
    out: List[str] = []

    def _walk(node: Any) -> None:
        tag = node.tag.split("}")[-1] if isinstance(node.tag, str) else ""
        if tag == "Fallback":
            return
        # Format Word oMath fractions m:f as (num/den) so formulas like R_T = 1/8,7 + 0,03/2,04 parse cleanly!
        if tag == "f":
            num_parts: List[str] = []
            den_parts: List[str] = []
            for ch in node:
                ct = ch.tag.split("}")[-1] if isinstance(ch.tag, str) else ""
                if ct == "num":
                    num_parts.append(_docx_elem_text_clean(ch))
                elif ct == "den":
                    den_parts.append(_docx_elem_text_clean(ch))
            if num_parts and den_parts:
                out.append(f"{''.join(num_parts)}/{''.join(den_parts)}")
                return
        if tag == "t" and node.text:
            out.append(node.text)
        elif tag == "tab":
            out.append(" ")
        for ch in node:
            _walk(ch)

    _walk(elem)
    return re.sub(r"\s+", " ", "".join(out)).strip()


def _extract_docx(path: Path, doc: ExtractedDocument) -> None:
    d = docx.Document(str(path))
    sec_hint = detect_section(doc.file_name)
    para_lines: List[str] = []
    for p in d.paragraphs:
        txt = _docx_elem_text_clean(p._element)
        if not txt:
            continue
        para_lines.append(txt)
        style_name = (p.style.name if p.style else "") or ""
        m_lvl = re.search(r"(?:Heading|Заголовок)\s*(\d+)", style_name, re.IGNORECASE)
        lvl = int(m_lvl.group(1)) if m_lvl else 0
        doc.docx_blocks.append((lvl, txt))

    joined_paras = "\n".join(para_lines)
    doc.pages_text.append(("Текст документа", joined_paras))
    doc.pages.append(PageRecord(location="Текст документа", text=joined_paras, page_physical=1, page_logical=None))

    # Extract headers & footers (title blocks / GOST stamps) cleanly without mc:Fallback duplicates
    hf_lines: List[str] = []
    seen_hf = set()
    for sec in d.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            if hf is not None:
                t = _docx_elem_text_clean(hf._element)
                if t and t not in seen_hf:
                    seen_hf.add(t)
                    hf_lines.append(t)
    if hf_lines:
        hf_joined = "\n".join(hf_lines)
        doc.pages_text.append(("Колонтитулы / Штампы", hf_joined))
        doc.pages.append(PageRecord(location="Колонтитулы / Штампы", text=hf_joined, page_physical=None, page_logical=None))

    for t_idx, tbl in enumerate(d.tables, start=1):
        clean_rows: List[List[str]] = []
        for row in tbl.rows:
            vals = [_normalize_cell(_docx_elem_text_clean(cell._tc)) for cell in row.cells]
            if any(vals):
                clean_rows.append(vals)
        if len(clean_rows) >= 2:
            headers = clean_rows[0]
            body = clean_rows[1:]
            role = classify_table_role(headers, body, doc.file_name, section_hint=sec_hint)
            doc.tables.append(
                ExtractedTable(
                    source_file=doc.file_name,
                    location=f"Табл. {t_idx}",
                    headers=headers,
                    rows=body,
                    role=role,
                )
            )
        if clean_rows:
            flat = "\n".join(" | ".join(r) for r in clean_rows)
            loc = f"Табл. {t_idx}"
            doc.pages_text.append((loc, flat))
            doc.pages.append(PageRecord(location=loc, text=flat, page_physical=None, page_logical=None))


def _extract_xlsx(path: Path, doc: ExtractedDocument) -> None:
    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    try:
        for s_idx, sheet_name in enumerate(wb.sheetnames, start=1):
            ws = wb[sheet_name]
            if getattr(ws, "sheet_state", "visible") != "visible":
                continue
            all_rows: List[List[str]] = []
            for raw_row in ws.iter_rows(values_only=True):
                vals = [_normalize_cell(v) for v in raw_row]
                if any(vals):
                    all_rows.append(vals)
            if not all_rows:
                continue

            flat = "\n".join(" | ".join(r) for r in all_rows[:300])
            loc = f"Лист '{sheet_name}'"
            doc.pages_text.append((loc, flat))
            doc.pages.append(PageRecord(location=loc, text=flat, page_physical=s_idx, page_logical=None))

            hdr_idx = 0
            for i, row in enumerate(all_rows[:25]):
                joined = " ".join(row).lower()
                if any(k in joined for k in ("наименование", "обоснование", "ед.", "кол-во", "количество", "масса")):
                    hdr_idx = i
                    break
            headers = all_rows[hdr_idx]
            body = all_rows[hdr_idx + 1:]
            if body:
                role = classify_table_role(headers, body, f"{doc.file_name} {sheet_name}")
                doc.tables.append(
                    ExtractedTable(
                        source_file=doc.file_name,
                        location=loc,
                        headers=headers,
                        rows=body,
                        role=role,
                    )
                )
    finally:
        wb.close()


def _extract_xls(path: Path, doc: ExtractedDocument) -> None:
    try:
        import xlrd
    except ImportError:
        doc.errors.append(f"{path.name}: для чтения .xls требуется xlrd>=2.0.1")
        return
    wb = xlrd.open_workbook(str(path))
    try:
        for idx in range(wb.nsheets):
            sh = wb.sheet_by_index(idx)
            if getattr(sh, "visibility", 0) != 0:
                continue
            sheet_name = sh.name
            all_rows: List[List[str]] = []
            for r in range(sh.nrows):
                vals = []
                for c in range(sh.ncols):
                    v = sh.cell_value(r, c)
                    if isinstance(v, float) and v.is_integer():
                        vals.append(str(int(v)))
                    else:
                        vals.append(_normalize_cell(v) if v not in (None, "") else "")
                if any(vals):
                    all_rows.append(vals)
            if not all_rows:
                continue

            flat = "\n".join(" | ".join(r) for r in all_rows[:300])
            loc = f"Лист '{sheet_name}'"
            doc.pages_text.append((loc, flat))
            doc.pages.append(PageRecord(location=loc, text=flat, page_physical=idx + 1, page_logical=None))

            hdr_idx = 0
            for i, row in enumerate(all_rows[:25]):
                joined = " ".join(row).lower()
                if any(k in joined for k in ("наименование", "обоснование", "ед.", "кол-во", "количество", "масса")):
                    hdr_idx = i
                    break
            headers = all_rows[hdr_idx]
            body = all_rows[hdr_idx + 1:]
            if body:
                role = classify_table_role(headers, body, f"{doc.file_name} {sheet_name}")
                doc.tables.append(
                    ExtractedTable(
                        source_file=doc.file_name,
                        location=loc,
                        headers=headers,
                        rows=body,
                        role=role,
                    )
                )
    finally:
        wb.release_resources()


def _extract_markdown(path: Path, doc: ExtractedDocument) -> None:
    text = path.read_text(encoding="utf-8", errors="replace")
    doc.pages_text.append(("Markdown", text))
    doc.pages.append(PageRecord(location="Markdown", text=text, page_physical=1, page_logical=None))


def extract_document(
    path: Path,
    ocr_scans: bool = False,
    ocr_engine: Any = None,
    progress_cb: Optional[Any] = None,
    cancel_event: Optional[threading.Event] = None,
) -> ExtractedDocument:
    path = Path(path)
    ext = path.suffix.lower()
    sha_before = compute_sha256(path)
    doc = ExtractedDocument(
        file_path=str(path),
        file_name=path.name,
        file_ext=ext,
        sha256=sha_before,
        section="ОБЩ",
        doc_role="TEXT_DOC",
    )

    try:
        if ext == ".pdf":
            used_pymupdf = _extract_pdf_with_pymupdf(path, doc)
            if not used_pymupdf:
                used_pdfium = _extract_pdf_with_pypdfium2(path, doc)
                if not used_pdfium:
                    _extract_pdf_with_pypdf(path, doc)
                # Layer 2 fallback via pypdf when PyMuPDF wasn't used
                _merge_pdf_shx_annotations(path, doc)
            # Layer 3: Optional offline RapidOCR fallback strictly on remaining unreadable pages
            if ocr_scans:
                _apply_rapidocr_fallback(
                    path,
                    doc,
                    ocr_engine=ocr_engine,
                    progress_cb=progress_cb,
                    cancel_event=cancel_event,
                )
            if doc.tables:
                doc.tables = _merge_multipage_tables(doc.tables)
        elif ext == ".docx":
            _extract_docx(path, doc)
        elif ext in (".xlsx", ".xlsm"):
            _extract_xlsx(path, doc)
        elif ext == ".xls":
            _extract_xls(path, doc)
        elif ext == ".md":
            _extract_markdown(path, doc)
        else:
            doc.errors.append(f"Неподдерживаемый формат файла: {ext}")
    except Exception as exc:
        doc.errors.append(f"Ошибка чтения {path.name}: {exc}")

    # Strict read-only invariant check
    sha_after = compute_sha256(path)
    if sha_after != sha_before:
        raise RuntimeError(f"Нарушена целостность исходного файла: {path}")

    doc.section = detect_section(doc.file_name, doc.full_text)
    roles = {t.role for t in doc.tables if t.role != "UNKNOWN"}
    if doc.section == "СМ" or "ESTIMATE" in roles:
        doc.doc_role = "ESTIMATE" if "SPEC" not in roles else "MIXED"
    elif "SPEC" in roles:
        doc.doc_role = "SPEC"
    else:
        doc.doc_role = "TEXT_DOC"
    return doc
