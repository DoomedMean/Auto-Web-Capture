import base64
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document

import main


def add_case(doc, number, title, header=False):
    table = doc.add_table(rows=4 if header else 3, cols=2)
    row = 1 if header else 0
    table.cell(row, 0).text = number
    table.cell(row, 1).text = title
    table.cell(row + 1, 0).text = "Hasil Unit Test"
    return table


class CaseTitleTests(unittest.TestCase):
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

    def test_pipeline_updates_existing_and_copied_titles_and_injects_images(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            doc = Document()
            add_case(doc, "1.1.1", "Normal Inquiry")
            doc.add_page_break()
            add_case(doc, "1.1.2", "Existing case", header=True)
            doc.save(str(root / "template.docx"))
            cases = root / "cases.txt"
            cases.write_text("Normal Payment\n\nOther payment\n", encoding="utf-8")
            image = root / "shot.png"
            image.write_bytes(base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8"
                "/x8AAwMCAO+/aN8AAAAASUVORK5CYII="
            ))
            cfg = {**main.DEFAULT_CONFIG, "template": "template.docx", "title": "Test", "page": 1}
            sources = ["one", "two", "three", "four"]
            with patch.object(main, "APP_DIR", root), \
                 patch.object(main, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                 patch.object(main, "CASES_FILE", cases), \
                 patch.object(main, "take_screenshots", return_value=([image], {})) as capture, \
                 patch.object(main, "update_toc_page_numbers"):
                output, _ = main._run_pipeline(cfg, sources, lambda _: None, None, {})
            result = Document(str(output))
            tables = [main.get_case_table(result, 1, i) for i in range(4)]
            self.assertEqual(
                [(table.cell(main.case_row(table), 0).text, table.cell(main.case_row(table), 1).text)
                 for table in tables],
                [("1.1.1", "Normal Payment"), ("1.1.2", ""), ("1.1.3", "Other payment"), ("1.1.4", "")],
            )
            for table in tables:
                self.assertEqual(len(table.cell(main.case_row(table) + 1, 1)._tc.xpath(".//w:drawing")), 1)
            self.assertEqual([call.args[1] for call in capture.call_args_list], sources)
            self.assertEqual((output.parent / "cases.txt").read_text(encoding="utf-8"), cases.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
