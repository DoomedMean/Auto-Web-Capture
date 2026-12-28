import base64
import io
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from PIL import Image

from app import pipeline, word
from app import settings as app_settings


def add_case(doc, number, title, header=False):
    table = doc.add_table(rows=4 if header else 3, cols=2)
    row = 1 if header else 0
    table.cell(row, 0).text = number
    table.cell(row, 1).text = title
    table.cell(row + 1, 0).text = "Hasil Unit Test"
    return table


class CaseTitleTests(unittest.TestCase):
    def setUp(self):
        selector = patch.object(
            pipeline, "select_case_tables",
            side_effect=lambda doc, path, page, log: [table for table in doc.tables if word.case_row(table) is not None],
        )
        selector.start()
        self.addCleanup(selector.stop)

    def test_pipeline_uses_configured_dimensions_and_allows_result_row_to_split(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            doc = Document()
            section = doc.sections[0]
            section.page_width = Cm(21)
            section.left_margin = section.right_margin = Cm(2.5)
            table = add_case(doc, "3.1", "Test")
            for col, width in enumerate((4, 14)):
                table.columns[col].width = Cm(width)
                for row in table.rows:
                    row.cells[col].width = Cm(width)
            result_row = table.rows[1]
            result_row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            result_row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            doc.save(str(root / "template.docx"))
            image = root / "shot.png"
            image.write_bytes(base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8"
                "/x8AAwMCAO+/aN8AAAAASUVORK5CYII="))
            for requested in (6, 20):
                with self.subTest(requested=requested):
                    cfg = {**app_settings.DEFAULT_CONFIG, "template": "template.docx", "title": f"Test {requested}",
                           "page": 1, "image_width_cm": requested, "image_height_cm": 12,
                           "split_oversize_image": False}
                    with patch.object(pipeline, "APP_DIR", root), \
                         patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                         patch.object(app_settings, "CASES_FILE", root / "cases.txt"), \
                         patch.object(app_settings, "REMARKS_FILE", root / "remarks.txt"), \
                         patch.object(pipeline, "take_screenshots", return_value=([image], {})) as capture:
                        output, _ = pipeline._run_pipeline(cfg, ["one"], lambda _: None, None, {})
                    saved = Document(str(output))
                    shape = saved.inline_shapes[0]
                    self.assertAlmostEqual(shape.width.cm, requested, places=2)
                    ratio = capture.call_args.args[0]["_max_image_aspect_ratio"]
                    self.assertAlmostEqual(ratio, (12 - 0.2 - 0.03) / requested)
                    row = saved.tables[0].rows[1]
                    self.assertEqual(row._tr.trPr.find(qn("w:cantSplit")).get(qn("w:val")), "0")
                    self.assertEqual(row.height_rule, WD_ROW_HEIGHT_RULE.AT_LEAST)
                    self.assertFalse(row.cells[1].paragraphs[0].paragraph_format.keep_with_next)
                    image_id = shape._inline.graphic.graphicData.pic.blipFill.blip.embed
                    with Image.open(io.BytesIO(saved.part.related_parts[image_id].blob)) as padded:
                        self.assertEqual(padded.getpixel((0, 0))[3], 0)
                        self.assertGreater(padded.getpixel((0, padded.height - 1))[3], 0)

    def test_title_file_preserves_empty_lines_and_uses_config_directory(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "settings" / "cases.txt"
            with patch.object(app_settings, "CASES_FILE", path):
                self.assertEqual(app_settings.load_case_titles(), [])
                app_settings.save_case_titles(["Normal Inquiry", "", "Normal Payment", ""])
                self.assertEqual(app_settings.load_case_titles(), ["Normal Inquiry", "", "Normal Payment", ""])
                app_settings.save_case_titles([])
                self.assertEqual(app_settings.load_case_titles(), [])

    def test_case_numbers_follow_last_component_and_existing_layout(self):
        for number, next_number in (("1", "2"), ("1.1", "1.2"), ("1.1.1", "1.1.2"), ("1.09", "1.10")):
            for header in (False, True):
                with self.subTest(number=number, header=header):
                    doc = Document()
                    table = add_case(doc, number, "Normal Inquiry", header)
                    self.assertEqual(word.case_row(table), 1 if header else 0)
                    tables = word.ensure_case_tables(doc, [table], 2, lambda _: None)
                    new_table = tables[1]
                    self.assertEqual(new_table.cell(word.case_row(new_table), 0).text, next_number)
                    self.assertEqual(new_table.cell(word.case_row(new_table), 1).text, "Normal Inquiry")

    def test_existing_and_new_cases_follow_first_case_number(self):
        doc = Document()
        for _ in range(3):
            doc.add_page_break()
        add_case(doc, "3.1", "First")
        doc.add_page_break()
        add_case(doc, "1.1", "Second", header=True)
        doc.add_page_break()
        add_case(doc, "9.9", "Unselected")
        tables = word.ensure_case_tables(doc, doc.tables, 2, lambda _: None)
        self.assertEqual(tables[2].cell(0, 0).text, "9.9")
        doc._element.body.remove(tables[2]._tbl)
        tables = word.ensure_case_tables(doc, doc.tables, 3, lambda _: None)
        numbers = [table.cell(word.case_row(table), 0).text for table in tables]
        self.assertEqual(numbers, ["3.1", "3.2", "3.3"])

    def test_pipeline_updates_existing_and_copied_titles_and_injects_images(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            doc = Document()
            for _ in range(3):
                doc.add_page_break()
            add_case(doc, "3.1", "Normal Inquiry")
            doc.add_page_break()
            add_case(doc, "1.1", "Existing case", header=True)
            doc.save(str(root / "template.docx"))
            cases = root / "cases.txt"
            cases.write_text("Normal Payment\n\nOther payment\n", encoding="utf-8")
            image = root / "shot.png"
            image.write_bytes(base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8"
                "/x8AAwMCAO+/aN8AAAAASUVORK5CYII="
            ))
            cfg = {**app_settings.DEFAULT_CONFIG, "template": "template.docx", "title": "Test", "page": 4}
            sources = ["one", "two", "three", "four"]
            with patch.object(pipeline, "APP_DIR", root), \
                 patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                 patch.object(app_settings, "CASES_FILE", cases), \
                 patch.object(app_settings, "REMARKS_FILE", root / "remarks.txt"), \
                 patch.object(pipeline, "take_screenshots", return_value=([image], {})) as capture, \
                 patch.object(pipeline, "update_toc_page_numbers"):
                output, _ = pipeline._run_pipeline(cfg, sources, lambda _: None, None, {})
            result = Document(str(output))
            tables = result.tables
            self.assertEqual(
                [(table.cell(word.case_row(table), 0).text, table.cell(word.case_row(table), 1).text)
                 for table in tables],
                [("3.1", "Normal Payment"), ("3.2", ""), ("3.3", "Other payment"), ("3.4", "")],
            )
            for table in tables:
                self.assertEqual(len(table.cell(word.case_row(table) + 1, 1)._tc.xpath(".//w:drawing")), 1)
            self.assertEqual([call.args[1] for call in capture.call_args_list], sources)
            self.assertEqual((output.parent / "cases.txt").read_text(encoding="utf-8"), cases.read_text(encoding="utf-8"))

    def test_remarks_follow_endpoints_and_replace_only_the_matching_paragraph(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            doc = Document()
            for index in range(4):
                if index:
                    doc.add_page_break()
                table = add_case(doc, str(index + 1), f"Case {index + 1}")
                cell = table.cell(2, 1)
                cell.paragraphs[0].text = "Other expected result"
                paragraph = cell.add_paragraph()
                paragraph.add_run("Old result, ref")
                paragraph.add_run("f: xxx")
                cell.add_paragraph("Keep this paragraph")
            doc.save(str(root / "template.docx"))
            remarks = root / "remarks.txt"
            remarks.write_text("  Transaksi berhasil dengan reff: (#RRN) TEST saja  \n\nThird (#RRN)\n",
                               encoding="utf-8")
            cfg = {**app_settings.DEFAULT_CONFIG, "template": "template.docx", "title": "Test", "page": 1}
            values = [([], {"reff": "111"}), ([], {"reff": "222"}), ([], {}), ([], {})]
            with patch.object(pipeline, "APP_DIR", root), \
                 patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                 patch.object(app_settings, "CASES_FILE", root / "cases.txt"), \
                 patch.object(app_settings, "REMARKS_FILE", remarks), \
                 patch.object(pipeline, "take_screenshots", side_effect=values):
                output, _ = pipeline._run_pipeline(cfg, ["one", "two", "three", "four"], lambda _: None, None, {})
            saved = Document(str(output))
            actual = [[p.text for p in saved.tables[i].cell(2, 1).paragraphs]
                      for i in range(4)]
            self.assertEqual(actual, [
                ["Other expected result", "  Transaksi berhasil dengan reff: 111 TEST saja  ", "Keep this paragraph"],
                ["Other expected result", "Transaksi dengan reff: 222", "Keep this paragraph"],
                ["Other expected result", "Third RRN NOT FOUND", "Keep this paragraph"],
                ["Other expected result", "Transaksi dengan reff: RRN NOT FOUND", "Keep this paragraph"],
            ])
            self.assertEqual((output.parent / "remarks.txt").read_text(encoding="utf-8"),
                             remarks.read_text(encoding="utf-8"))

    def test_remark_replaces_all_rrn_tokens_without_altering_other_text(self):
        table = add_case(Document(), "1", "Test")
        table.cell(2, 1).text = "Result reff: xxx"
        word.fill_remark(table, "(#RRN) / (RRN) / (rrn) / RRN", r"A\123", lambda _: None)
        self.assertEqual(table.cell(2, 1).text, r"A\123 / A\123 / A\123 / RRN")

    def test_remark_without_token_is_preserved_when_rrn_is_missing(self):
        table = add_case(Document(), "1", "Test")
        table.cell(2, 1).text = "Result reff: xxx"
        messages = []
        word.fill_remark(table, "Manual remark", None, messages.append)
        self.assertEqual(table.cell(2, 1).text, "Manual remark")
        self.assertFalse(any("RRN NOT FOUND" in message for message in messages))

    def test_unrecognized_rrn_text_is_unchanged(self):
        table = add_case(Document(), "1", "Test")
        table.cell(2, 1).text = "Result reff: xxx"
        word.fill_remark(table, "reff: (rrn abc)", "123", lambda _: None)
        self.assertEqual(table.cell(2, 1).text, "reff: (rrn abc)")

    def test_whitespace_only_remark_uses_default(self):
        table = add_case(Document(), "1", "Test")
        table.cell(2, 1).text = "Result reff: xxx"
        word.fill_remark(table, "  ", "123", lambda _: None)
        self.assertEqual(table.cell(2, 1).text, "Transaksi dengan reff: 123")

    def test_remarks_file_preserves_blank_lines(self):
        with tempfile.TemporaryDirectory() as directory, \
             patch.object(app_settings, "REMARKS_FILE", Path(directory) / "remarks.txt"):
            app_settings.save_remarks([" first  ", "", "reff: (#RRN) ", ""])
            self.assertEqual(app_settings.load_remarks(), [" first  ", "", "reff: (#RRN) ", ""])


class WordPageSelectionTests(unittest.TestCase):
    def setUp(self):
        self.doc = Document()
        self.doc.add_table(rows=1, cols=1)
        add_case(self.doc, "1.1", "First")
        add_case(self.doc, "2.5", "Second")
        add_case(self.doc, "2.6", "Third")
        self.layout = {
            "pages": [1, 2, 3, 4, 5, 6],
            "tables": [
                {"start": 1, "end": 1},
                {"start": 2, "end": 4},
                {"start": 4, "end": 5},
                {"start": 6, "end": 6},
            ],
        }

    def select(self, page):
        with patch.object(word, "word_page_layout", return_value=self.layout):
            return word.select_case_tables(self.doc, Path("template.docx"), page, lambda _: None)

    def test_selects_case_starting_on_page_before_continuation_and_keeps_order(self):
        self.layout["pages"] = [0, 48, 49, 53, 54, 55]
        tables = self.select(53)
        self.assertEqual([table.cell(0, 0).text for table in tables], ["2.5", "2.6"])

    def test_selects_case_spanning_page(self):
        tables = self.select(3)
        self.assertEqual(tables[0].cell(0, 0).text, "1.1")

    def test_rejects_missing_ambiguous_and_invalid_positions(self):
        with self.assertRaisesRegex(RuntimeError, "was not found"):
            self.select(53)
        with self.assertRaisesRegex(RuntimeError, "No case table"):
            self.select(1)
        self.layout["pages"][4] = 4
        with self.assertRaisesRegex(RuntimeError, "occurs more than once"):
            self.select(4)
        self.layout["pages"][4] = 5
        self.layout["tables"][3] = {"start": 4, "end": 6}
        with self.assertRaisesRegex(RuntimeError, "More than one case"):
            self.select(4)
        self.layout["tables"].pop()
        with self.assertRaisesRegex(RuntimeError, "Could not verify"):
            self.select(4)

    def test_pipeline_injects_into_selected_case_without_changing_original(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            template = root / "template.docx"
            self.doc.save(str(template))
            original = template.read_bytes()
            self.layout["pages"] = [0, 48, 49, 53, 54, 55]
            cfg = {**app_settings.DEFAULT_CONFIG, "template": str(template), "title": "Test", "page": 53}
            messages = []
            with patch.object(pipeline, "APP_DIR", root), \
                 patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                 patch.object(app_settings, "CASES_FILE", root / "cases.txt"), \
                 patch.object(app_settings, "REMARKS_FILE", root / "remarks.txt"), \
                 patch.object(word, "word_page_layout", return_value=self.layout), \
                 patch.object(pipeline, "take_screenshots", return_value=([], {})):
                output, _ = pipeline._run_pipeline(cfg, ["one", "two"], messages.append, None, {})
            saved = Document(str(output))
            self.assertEqual(template.read_bytes(), original)
            self.assertEqual(saved.tables[1].cell(0, 1).text, "First")
            self.assertEqual(saved.tables[2].cell(0, 1).text, "")
            self.assertEqual(saved.tables[3].cell(0, 1).text, "")
            self.assertTrue(any("starting case 2.5" in message for message in messages))

    def test_word_pagination_errors_are_reported(self):
        failure = subprocess.CompletedProcess([], 1, stdout="", stderr="Word failed")
        with patch.object(word.subprocess, "run", return_value=failure), \
             self.assertRaisesRegex(RuntimeError, "Word failed"):
            word.word_page_layout(Path("template.docx"), lambda _: None)


if __name__ == "__main__":
    unittest.main()
