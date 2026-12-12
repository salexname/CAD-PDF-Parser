"""Standalone unit tests for cad_pdf_parser."""

import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from PIL import Image, ImageDraw

from cad_pdf_parser import (
    EXTRACTOR_PARSER_VERSION,
    ExtractedDocument,
    ExtractedTable,
    PageRecord,
    build_document_chunks,
    detect_heading,
    detect_printed_page_number,
    detect_section,
    extract_document,
)
from cad_pdf_parser.extractors import (
    _clean_blue_stamps_png,
    _compute_tile_grid,
    _dehyphenate_extracted_text,
    _evaluate_ocr_text_quality,
    _extract_gost_spec_table_from_spans,
    _extract_page_text_with_xycut,
    _get_pymupdf_text_flags,
    _is_garbled_text,
    _merge_multipage_tables,
    _merge_tile_ocr_texts,
    _preprocess_scan_contrast_png,
    _sort_blocks_xycut,
)


class TestCadPdfParser(unittest.TestCase):
    def test_version_and_section_detection(self) -> None:
        self.assertEqual(EXTRACTOR_PARSER_VERSION, "0.9.14")
        self.assertEqual(detect_section("01ПР-08_26-1-ТМ.pdf"), "ТМ")
        self.assertEqual(detect_section("01ПР-08_26-1-ОВ.pdf"), "ОВ")
        self.assertEqual(detect_section("01ПР-08_26-1-АС.pdf"), "АС")
        self.assertEqual(detect_section("Задание на проектирование ТЗ.pdf"), "ТЗ")

    def test_garbled_text_and_printed_page_detection(self) -> None:
        self.assertTrue(_is_garbled_text("\ufffd" * 25 + "abc"))
        self.assertFalse(_is_garbled_text("Обычный русский инженерный текст по СН 4.02.04-2019."))
        self.assertEqual(detect_printed_page_number("Заголовок\nТекст\nСтр. 14", is_cad_sheet=False), 14)
        # Bare dimension numbers on large CAD sheets must not be mistaken for page numbers
        self.assertIsNone(detect_printed_page_number("460\nЧертёж котельной\n1200", is_cad_sheet=True))

    def test_xycut_multicolumn_reading_order(self) -> None:
        boxes = [
            (40.0, 20.0, 780.0, 45.0, "ОБЩИЕ УКАЗАНИЯ"),
            (40.0, 70.0, 360.0, 110.0, "1. Левая колонка пункт первый"),
            (420.0, 70.0, 780.0, 110.0, "3. Правая колонка пункт третий"),
            (40.0, 125.0, 360.0, 165.0, "2. Левая колонка пункт второй"),
            (420.0, 125.0, 780.0, 165.0, "4. Правая колонка пункт четвертый"),
        ]
        ordered = _sort_blocks_xycut(boxes)
        self.assertEqual(
            [b[4] for b in ordered],
            [
                "ОБЩИЕ УКАЗАНИЯ",
                "1. Левая колонка пункт первый",
                "2. Левая колонка пункт второй",
                "3. Правая колонка пункт третий",
                "4. Правая колонка пункт четвертый",
            ],
        )

    def test_dehyphenation_and_pymupdf_flags(self) -> None:
        raw = (
            "Техническая модернизация с заменой на энер-\n"
            "гоэффективные котлы.\n"
            "Применены трубы по ГОСТ 379-\n"
            "2015, шифр 01ПР-08/26-\n"
            "АС, дизель-генератор, пере\u00adнос."
        )
        cleaned = _dehyphenate_extracted_text(raw)
        self.assertIn("энергоэффективные", cleaned)
        self.assertIn("перенос", cleaned)
        self.assertIn("ГОСТ 379-\n2015", cleaned)
        self.assertIn("01ПР-08/26-\nАС", cleaned)
        self.assertIn("дизель-генератор", cleaned)

        class _FakePyMuPDF:
            TEXTFLAGS_TEXT = 7
            TEXT_DEHYPHENATE = 64

        self.assertEqual(_get_pymupdf_text_flags(_FakePyMuPDF), 71)

        seen_calls = []

        class _FakeRect:
            width = 595.0
            height = 842.0

        class _FakePage:
            rect = _FakeRect()

            def get_text(self, mode, **kwargs):
                seen_calls.append((mode, kwargs))
                return "Преду-\nсматривается установка насо-\nсов." if mode == "text" else []

        txt = _extract_page_text_with_xycut(_FakePage(), is_cad_sheet=False, pymupdf_mod=_FakePyMuPDF)
        self.assertIn("Предусматривается", txt)
        self.assertIn("насосов", txt)
        self.assertEqual(seen_calls[0][1].get("flags"), 71)

    def test_tile_grid_and_seam_dedup(self) -> None:
        self.assertEqual(_compute_tile_grid(595.0, 842.0), (1, 1))
        cols, rows = _compute_tile_grid(2384.0, 1684.0)  # A1 landscape
        self.assertGreaterEqual(cols, 2)
        self.assertGreaterEqual(rows, 2)
        merged = _merge_tile_ocr_texts(["Строка А\nОбщая строка шва", "Общая строка шва\nСтрока Б"])
        self.assertEqual(merged.splitlines(), ["Строка А", "Общая строка шва", "Строка Б"])

    def test_blue_stamp_removal_contrast_and_quality_scoring(self) -> None:
        img_plain = Image.new("RGB", (200, 100), (255, 255, 255))
        ImageDraw.Draw(img_plain).rectangle([20, 40, 180, 55], fill=(20, 20, 20))
        buf_p = io.BytesIO()
        img_plain.save(buf_p, format="PNG")
        self.assertIsNone(_clean_blue_stamps_png(buf_p.getvalue()))

        img_st = Image.new("RGB", (200, 100), (255, 255, 255))
        d = ImageDraw.Draw(img_st)
        d.ellipse([60, 15, 140, 85], outline=(30, 70, 210), width=6)
        d.rectangle([20, 45, 50, 55], fill=(15, 15, 15))
        buf_s = io.BytesIO()
        img_st.save(buf_s, format="PNG")
        cleaned = _clean_blue_stamps_png(buf_s.getvalue())
        self.assertIsNotNone(cleaned)
        cleaned_img = Image.open(io.BytesIO(cleaned)).convert("RGB")
        self.assertEqual(cleaned_img.getpixel((100, 17)), (255, 255, 255))
        self.assertLess(cleaned_img.getpixel((30, 50))[0], 40)

        prep = _preprocess_scan_contrast_png(buf_p.getvalue())
        self.assertIsNotNone(prep)
        self.assertTrue(prep.startswith(b"\x89PNG\r\n\x1a\n"))

        self.assertGreater(
            _evaluate_ocr_text_quality("Котельная мощностью 0,7 МВт по СН 4.02.04-2019"),
            _evaluate_ocr_text_quality(" ||| ~^ 1") + 40.0,
        )

    def test_gost_spec_superscript_and_multipage_summary_merge(self) -> None:
        spans = [
            (55, 40, 85, 52, "Позиция"),
            (100, 40, 320, 52, "Наименование и техническая характеристика"),
            (360, 40, 470, 52, "Тип, марка"),
            (620, 40, 670, 52, "Единица измерения"),
            (690, 40, 735, 52, "Коли-чество"),
            (60, 130, 75, 142, "1"),
            (105, 130, 300, 142, "Изоляция цилиндрами минераловатными"),
            (365, 130, 430, 142, "МП-100"),
            (630, 130, 642, 142, "м"),
            (643, 126, 650, 136, "3"),
            (700, 130, 730, 142, "10,3"),
            (60, 160, 75, 172, "2"),
            (105, 160, 300, 172, "Насос циркуляционный сетевой"),
            (365, 160, 430, 172, "НЦ-50"),
            (630, 160, 650, 172, "шт."),
            (700, 160, 720, 172, "2"),
        ]
        tbl = _extract_gost_spec_table_from_spans(spans, "spec.pdf", "Стр. 1 PDF", section_hint="ТМ")
        self.assertIsNotNone(tbl)
        self.assertEqual(tbl.role, "SPEC")
        self.assertEqual(tbl.rows[0][3], "м3")
        self.assertEqual(tbl.rows[0][4], "10,3")

        t1 = ExtractedTable(
            source_file="AS.pdf", location="Стр. 14 PDF, Табл. 1",
            headers=["№", "Наименование помещения", "Площадь, м²"],
            rows=[["1", "Котельный зал", "200.0"], ["2", "Насосная", "100.0"]],
            role="SUMMARY",
        )
        t2 = ExtractedTable(
            source_file="AS.pdf", location="Стр. 15 PDF, Табл. 1",
            headers=["№", "Наименование помещения", "Площадь, м²"],
            rows=[["3", "Операторская", "25.0"], ["", "Итого", "325.0"]],
            role="SUMMARY",
        )
        merged = _merge_multipage_tables([t1, t2])
        self.assertEqual(len(merged), 1)
        self.assertIn("14–15", merged[0].location)
        self.assertEqual(len(merged[0].rows), 4)

    def test_docx_extraction_cache_roundtrip_chunking_and_cli(self) -> None:
        with tempfile.TemporaryDirectory(prefix="cad_parser_test_") as td:
            root = Path(td)
            dx = root / "01ПР-08_26-1-ТМ.docx"
            d = Document()
            d.add_heading("1 Общие сведения", level=1)
            d.add_paragraph("Проектом предусмотрена установка двух водогрейных котлов мощностью 0,35 МВт.")
            t = d.add_table(rows=2, cols=3)
            t.rows[0].cells[0].text = "Показатель"
            t.rows[0].cells[1].text = "Ед. изм."
            t.rows[0].cells[2].text = "Значение"
            t.rows[1].cells[0].text = "Тепловая мощность"
            t.rows[1].cells[1].text = "МВт"
            t.rows[1].cells[2].text = "0.7"
            d.save(str(dx))

            doc = extract_document(dx)
            self.assertEqual(doc.section, "ТМ")
            self.assertEqual(len(doc.tables), 1)
            self.assertIn("водогрейных котлов", doc.full_text)

            # Cache round-trip
            cached = doc.to_cache_dict()
            restored = ExtractedDocument.from_cache_dict(cached, str(dx), dx.name)
            self.assertTrue(restored.from_cache)
            self.assertEqual(restored.section, "ТМ")
            self.assertEqual(len(restored.tables), 1)

            # Chunker heading & header/footer stripping on PDF pages
            self.assertEqual(detect_heading("1.2 Основные технические решения")[0], 2)
            pages = [
                PageRecord(
                    location=f"Стр. {pi} PDF",
                    text=(
                        f"Колонтитул тома 01ПР-08/26\n"
                        f"Уникальный абзац страницы {pi} про тепломеханические решения.\n"
                        f"Описание трубопроводов контура {pi}.\n"
                        f"Расчётные параметры теплоносителя {pi}.\n"
                        f"Лист {pi} из 5"
                    ),
                    page_physical=pi,
                    page_logical=pi,
                )
                for pi in range(1, 6)
            ]
            pdf_doc = ExtractedDocument(
                file_path="doc.pdf", file_name="doc.pdf", file_ext=".pdf",
                sha256="abc", section="ТМ", doc_role="TEXT_DOC",
                pages_text=[(p.location, p.text) for p in pages],
                pages=pages,
            )
            chunks = build_document_chunks(pdf_doc)
            joined = "\n".join(c["content"] for c in chunks)
            self.assertIn("Уникальный абзац страницы 3", joined)
            self.assertNotIn("Колонтитул тома 01ПР-08/26", joined)
            self.assertNotIn("Лист 3 из 5", joined)

            # CLI JSON smoke test
            out_json = root / "out.json"
            cp = subprocess.run(
                [sys.executable, "-m", "cad_pdf_parser", str(dx), "--format", "json", "--chunks", "-o", str(out_json)],
                capture_output=True,
                text=True,
            )
            self.assertEqual(cp.returncode, 0, cp.stderr)
            parsed = json.loads(out_json.read_text(encoding="utf-8"))
            self.assertEqual(parsed["section"], "ТМ")
            self.assertTrue(len(parsed["chunks"]) >= 1)


if __name__ == "__main__":
    unittest.main()
