# CAD PDF Parser

[English](README.md) | [Русский](README.ru.md)

[![Tests](https://github.com/salexname/CAD-PDF-Parser/actions/workflows/tests.yml/badge.svg)](https://github.com/salexname/CAD-PDF-Parser/actions/workflows/tests.yml)
[![Python](https://img.shields.io/badge/Python-3.10%20--%203.14-blue.svg)](#установка)
[![OCR](https://img.shields.io/badge/OCR-RapidOCR%20%28PP--OCRv5%20ONNX%29-green.svg)](#трёхслойный-конвейер-чтения-pdf)
[![Lightweight](https://img.shields.io/badge/No%20Docker%20%7C%20No%20Java%20%7C%20No%20PyTorch-orange.svg)](#сравнение-подходов)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Parser Version](https://img.shields.io/badge/Parser-v0.9.14-informational.svg)](#структура-данных)

Детерминированный офлайн-парсер проектно-сметной и инженерной документации (`.pdf`, `.docx`, `.xlsx`, `.xlsm`, `.xls`, `.md`) на чистом Python для Windows и Linux. Заточен под реальные русскоязычные PDF-чертежи из САПР (`А4–А0`: AutoCAD, nanoCAD, Revit, КОМПАС-3D и др.), спецификации по **ГОСТ 21.110**, ведомости объёмов работ (**ВОР**), пояснительные записки и отсканированные `ТЗ`/`ТУ` с круглыми печатями — **без Docker, Java, Poppler, PyTorch, PaddlePaddle и OpenCV**.

---

## Ключевые возможности

* **Трёхслойное чтение PDF:** текстовый слой (`PyMuPDF` → `pypdfium2` → `pypdf`) + текстовые аннотации SHX из САПР (`/Annots`, `PDFSHX=1`) + точечный офлайн-OCR (`RapidOCR` на ONNX-весах **PaddleOCR `PP-OCRv5`** для кириллицы `ESLAV`/`CYRILLIC` с откатом на `PP-OCRv4`).
* **Работа с большими чертежами `А2–А0`:** автоматическая нарезка листов на перекрывающиеся тайлы для OCR с дедупликацией швов, снятие лимитов парсера `pypdf` (`100 000 000` токенов) и координатный X/Y-сборщик таблиц без зависаний на тяжёлой векторной графике.
* **Умный триаж страниц на OCR:** на распознавание отправляются только проблемные листы — пустые сканы (`< 20` симв.), битая кодировка `ToUnicode`/mojibake (`\uFFFD`, PUA, Latin-1), растр `≥ 45%` листа поверх малого текста, штамп без чертежа (`> 1500` примитивов) или чертёж с текстом в кривых (`≥ 400` векторных линий при `< 85` символах).
* **Очистка синих и фиолетовых печатей без OpenCV:** перед OCR сканов `ТЗ`/`ТУ` на `Pillow + numpy` обесцвечиваются круглые печати (`≥ 0,08%` площади), а при слабом качестве текста выполняется контрастный повтор с автоматическим выбором лучшего результата по оценке кириллицы.
* **Порядок чтения `XY-Cut++` и склейка переносов:** многоколоночные листы общих указаний читаются строго по колонкам сверху вниз; включён флаг `PyMuPDF TEXT_DEHYPHENATE` + безопасная склейка русских переносов (сохраняет шифры, ГОСТы и составные дефисы).
* **Специализированный разбор таблиц ПСД:** координатный парсер спецификаций **ГОСТ 21.110** (со склейкой верхних индексов `м²`/`м³` и поддержкой `/Annots`), детектор ведомостей демонтажа (**ВОР**), склейка многостраничных сводных таблиц (`SUMMARY`) и протяжка вертикально объединённых ячеек.
* **Структурное чанкирование под FTS5 / RAG:** модуль `cad_pdf_parser.chunker` строит чанки с иерархией заголовков, двойной нумерацией страниц (физическая PDF + печатная) и фильтрацией повторяющихся верхних/нижних колонтитулов (`≥ 50%` страниц) без потери исходного текста штампов.
* **Скорость и целостность:** сериализуемый кэш по `SHA256 + ocr_mode + EXTRACTOR_PARSER_VERSION` и строгая проверка неизменности исходного файла до и после чтения (`read-only invariant`).

---

## Трёхслойный конвейер чтения PDF

```text
PDF-файл (read-only + SHA256)
  │
  ├─► Слой 1: Текстовый слой + таблицы
  │     PyMuPDF (TEXT_DEHYPHENATE + XY-Cut++) ──(fallback)──► pypdfium2 ──► pypdf
  │     • Спецификации ГОСТ 21.110 (по координатам шапки + склейка м²/м³)
  │     • Ведомости демонтажа ВОР
  │     • find_tables() + X/Y-сборщик для тяжёлых CAD-листов
  │
  ├─► Слой 2: САПР SHX /Annots (/Contents)
  │     Мгновенное восстановление текста чертежей, выгруженных с PDFSHX=1
  │
  ├─► Триаж страниц (постранично)
  │     Пустой лист | Битый ToUnicode/mojibake | Растр ≥ 45% | Текст в кривых
  │        │
  │        ▼ (только для помеченных страниц при ocr_scans=True)
  ├─► Слой 3: Офлайн RapidOCR (PP-OCRv5 ESLAV/CYRILLIC, ONNX CPU)
  │     • Тайлинг листов А2–А0 (DPI 230) + дедупликация швов
  │     • Pass 2: удаление синих/фиолетовых печатей (Pillow + numpy)
  │     • Pass 3: контрастирование блёклых сканов + оценка качества текста
  │
  └─► Постобработка
        • Безопасная склейка переносов слов (_dehyphenate_extracted_text)
        • Склейка многостраничных SUMMARY-таблиц и протяжка объединённых ячеек
        • Определение марки раздела (ТМ, ОВ, ВК, ЭМ, АТМ, АС, КМ, ГП, ТЗ, ТУ…)
        • Структурный чанкинг (chunker.py) с отсечкой сквозных колонтитулов
```

---

## Сравнение подходов

| Параметр | CAD PDF Parser (`v0.9.14`) | Типовые OCR/VLM-парсеры (`dedoc`, `Docling`, `OpenDataLoader`, `nopaddle`) |
| :--- | :--- | :--- |
| **Стек и вес** | Чистый Python + ONNX (~80–100 МБ с OCR) | Java 11+, Poppler, OpenCV, PyTorch/PaddlePaddle или VLM 1,3–3,7 ГБ |
| **Совместимость с Python** | Python 3.10 – 3.14 (Windows / Linux, CPU) | Часто ограничены Python ≤ 3.12–3.13, требуют GPU для скорости |
| **САПР `PDFSHX=1` (`/Annots`)** | Читается напрямую за миллисекунды | Не поддерживается (гонит весь чертёж в OCR) |
| **Чертежи `А2–А0`** | Тайлинг высокого DPI + дедупликация швов | Рендер листа целиком или сжатие до `800×800 px` |
| **Спецификации ГОСТ 21.110 и ВОР** | Встроенные координатные парсеры + склейка `м²`/`м³` | Только общие таблицы без отраслевой классификации |
| **Штампы и колонтитулы** | Сохраняются для аудита, фильтруются только в FTS5 | Часто отбрасываются целиком на этапе детектора макета |

---

## Установка

### Базовый пакет (цифровые PDF, САПР SHX, Word, Excel, Markdown)

```bash
git clone https://github.com/salexname/CAD-PDF-Parser.git
cd CAD-PDF-Parser
pip install -e .
```

Или напрямую с GitHub:

```bash
pip install "git+https://github.com/salexname/CAD-PDF-Parser.git"
```

### С опциональным офлайн-OCR (сканы и шрифты в кривых)

```bash
pip install -e ".[ocr]"
# или напрямую с GitHub:
pip install "cad-pdf-parser[ocr] @ git+https://github.com/salexname/CAD-PDF-Parser.git"
```

---

## Быстрый старт

### Из Python

```python
from pathlib import Path
from cad_pdf_parser import (
    build_document_chunks,
    extract_document,
    get_ocr_status,
)

print(get_ocr_status())

doc = extract_document(Path("project-TM.pdf"), ocr_scans=True)
print(f"Раздел: {doc.section} | Роль: {doc.doc_role} | Страниц: {len(doc.pages)}")
print(f"Восстановлено SHX: {doc.shx_recovered_count} | OCR: {doc.ocr_recovered_count}")

chunks = build_document_chunks(doc, max_chars=900)
for ch in chunks[:3]:
    print(ch["page_label"], "|", ch["section_path"], "->", ch["content"][:120])
```

### Из командной строки (CLI)

```bash
cad-pdf-parser --ocr-status
# или: python -m cad_pdf_parser --ocr-status

cad-pdf-parser drawing.pdf --ocr --format markdown -o drawing.md
cad-pdf-parser spec.pdf --format json --chunks -o spec.json
```

---

## Структура данных

* `pages: List[PageRecord]` — постраничные записи (физический и печатный номер страницы, `source_layer`, размеры листа в пунктах, флаг и причина `needs_ocr`).
* `pages_text: List[Tuple[str, str]]` — пары `(метка_страницы, текст)` для быстрой проверки правил и артефактов.
* `tables: List[ExtractedTable]` — извлечённые таблицы с ролью (`SPEC`, `DEMONTAGE_VOR`, `ESTIMATE`, `SUMMARY`, `UNKNOWN`), заголовками и строками.
* `to_cache_dict()` / `from_cache_dict()` — сериализация в кэш с привязкой к `EXTRACTOR_PARSER_VERSION`.

---

## Тесты

```bash
python -m unittest discover -s tests -v
```

---

## Лицензия и примечание

MIT License — см. файл [LICENSE](LICENSE).

*Независимый проект с открытым исходным кодом, не аффилирован с Autodesk или другими разработчиками САПР.*
