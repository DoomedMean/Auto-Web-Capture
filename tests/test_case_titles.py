import base64
import io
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

import main


def add_case(doc, number, title, header=False):
    table = doc.add_table(rows=4 if header else 3, cols=2)
    row = 1 if header else 0
    table.cell(row, 0).text = number
    table.cell(row, 1).text = title
    table.cell(row + 1, 0).text = "Hasil Unit Test"
    return table


class CaseTitleTests(unittest.TestCase):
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
                    cfg = {**main.DEFAULT_CONFIG, "template": "template.docx", "title": f"Test {requested}",
                           "page": 1, "image_width_cm": requested, "image_height_cm": 12,
                           "split_oversize_image": False}
                    with patch.object(main, "APP_DIR", root), \
                         patch.object(main, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                         patch.object(main, "CASES_FILE", root / "cases.txt"), \
                         patch.object(main, "REMARKS_FILE", root / "remarks.txt"), \
                         patch.object(main, "take_screenshots", return_value=([image], {})) as capture:
                        output, _ = main._run_pipeline(cfg, ["one"], lambda _: None, None, {})
                    saved = Document(str(output))
                    shape = saved.inline_shapes[0]
                    self.assertAlmostEqual(shape.width.cm, requested, places=2)
                    ratio = capture.call_args.args[0]["_max_image_aspect_ratio"]
                    self.assertAlmostEqual(ratio, (12 - 0.2 - 0.03) / requested)
                    row = main.get_case_table(saved, 1).rows[1]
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
            with patch.object(main, "CASES_FILE", path):
                self.assertEqual(main.load_case_titles(), [])
                main.save_case_titles(["Normal Inquiry", "", "Normal Payment", ""])
                self.assertEqual(main.load_case_titles(), ["Normal Inquiry", "", "Normal Payment", ""])
                main.save_case_titles([])
                self.assertEqual(main.load_case_titles(), [])

    def test_case_numbers_follow_last_component_and_existing_layout(self):
        for number, next_number in (("1", "2"), ("1.1", "1.2"), ("1.1.1", "1.1.2"), ("1.09", "1.10")):
            for header in (False, True):
                with self.subTest(number=number, header=header):
                    doc = Document()
                    table = add_case(doc, number, "Normal Inquiry", header)
                    self.assertEqual(main.case_row(table), 1 if header else 0)
                    main.ensure_case_tables(doc, 1, 2, lambda _: None)
                    new_table = main.get_case_table(doc, 1, 1)
                    self.assertEqual(new_table.cell(main.case_row(new_table), 0).text, next_number)
                    self.assertEqual(new_table.cell(main.case_row(new_table), 1).text, "Normal Inquiry")

    def test_existing_and_new_cases_follow_first_case_number(self):
        doc = Document()
        for _ in range(3):
            doc.add_page_break()
        add_case(doc, "3.1", "First")
        doc.add_page_break()
        add_case(doc, "1.1", "Second", header=True)
        doc.add_page_break()
        add_case(doc, "9.9", "Unselected")
        main.ensure_case_tables(doc, 4, 2, lambda _: None)
        self.assertEqual(main.get_case_table(doc, 4, 2).cell(0, 0).text, "9.9")
        doc._element.body.remove(main.get_case_table(doc, 4, 2)._tbl)
        main.ensure_case_tables(doc, 4, 3, lambda _: None)
        tables = [main.get_case_table(doc, 4, i) for i in range(3)]
        numbers = [table.cell(main.case_row(table), 0).text for table in tables]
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
            cfg = {**main.DEFAULT_CONFIG, "template": "template.docx", "title": "Test", "page": 4}
            sources = ["one", "two", "three", "four"]
            with patch.object(main, "APP_DIR", root), \
                 patch.object(main, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                 patch.object(main, "CASES_FILE", cases), \
                 patch.object(main, "REMARKS_FILE", root / "remarks.txt"), \
                 patch.object(main, "take_screenshots", return_value=([image], {})) as capture, \
                 patch.object(main, "update_toc_page_numbers"):
                output, _ = main._run_pipeline(cfg, sources, lambda _: None, None, {})
            result = Document(str(output))
            tables = [main.get_case_table(result, 4, i) for i in range(4)]
            self.assertEqual(
                [(table.cell(main.case_row(table), 0).text, table.cell(main.case_row(table), 1).text)
                 for table in tables],
                [("3.1", "Normal Payment"), ("3.2", ""), ("3.3", "Other payment"), ("3.4", "")],
            )
            for table in tables:
                self.assertEqual(len(table.cell(main.case_row(table) + 1, 1)._tc.xpath(".//w:drawing")), 1)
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
            cfg = {**main.DEFAULT_CONFIG, "template": "template.docx", "title": "Test", "page": 1}
            values = [([], {"reff": "111"}), ([], {"reff": "222"}), ([], {}), ([], {})]
            with patch.object(main, "APP_DIR", root), \
                 patch.object(main, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                 patch.object(main, "CASES_FILE", root / "cases.txt"), \
                 patch.object(main, "REMARKS_FILE", remarks), \
                 patch.object(main, "take_screenshots", side_effect=values):
                output, _ = main._run_pipeline(cfg, ["one", "two", "three", "four"], lambda _: None, None, {})
            saved = Document(str(output))
            actual = [[p.text for p in main.get_case_table(saved, 1, i).cell(2, 1).paragraphs]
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
        main.fill_remark(table, "(#RRN) / (RRN) / (rrn) / RRN", r"A\123", lambda _: None)
        self.assertEqual(table.cell(2, 1).text, r"A\123 / A\123 / A\123 / RRN")

    def test_remark_without_token_is_preserved_when_rrn_is_missing(self):
        table = add_case(Document(), "1", "Test")
        table.cell(2, 1).text = "Result reff: xxx"
        messages = []
        main.fill_remark(table, "Manual remark", None, messages.append)
        self.assertEqual(table.cell(2, 1).text, "Manual remark")
        self.assertFalse(any("RRN NOT FOUND" in message for message in messages))

    def test_unrecognized_rrn_text_is_unchanged(self):
        table = add_case(Document(), "1", "Test")
        table.cell(2, 1).text = "Result reff: xxx"
        main.fill_remark(table, "reff: (rrn abc)", "123", lambda _: None)
        self.assertEqual(table.cell(2, 1).text, "reff: (rrn abc)")

    def test_whitespace_only_remark_uses_default(self):
        table = add_case(Document(), "1", "Test")
        table.cell(2, 1).text = "Result reff: xxx"
        main.fill_remark(table, "  ", "123", lambda _: None)
        self.assertEqual(table.cell(2, 1).text, "Transaksi dengan reff: 123")

    def test_remarks_file_preserves_blank_lines(self):
        with tempfile.TemporaryDirectory() as directory, \
             patch.object(main, "REMARKS_FILE", Path(directory) / "remarks.txt"):
            main.save_remarks([" first  ", "", "reff: (#RRN) ", ""])
            self.assertEqual(main.load_remarks(), [" first  ", "", "reff: (#RRN) ", ""])


if __name__ == "__main__":
    unittest.main()
