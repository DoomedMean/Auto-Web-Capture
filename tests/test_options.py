import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from docx import Document
from docx.oxml.ns import qn

from app import capture, pipeline
from app import settings as app_settings, stop as app_stop


class SettingsTests(unittest.TestCase):
    def test_old_config_gets_new_defaults(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "config.json"
            path.write_text(json.dumps({"title": "Existing"}), encoding="utf-8")
            with patch.object(app_settings, "CONFIG_FILE", path):
                settings = app_settings.load_config()
            self.assertEqual(settings["title"], "Existing")
            self.assertFalse(settings["show_details"])
            self.assertFalse(settings["update_toc"])
            self.assertFalse(settings["use_custom_css"])
            self.assertFalse(settings["disable_website_css"])
            self.assertFalse(settings["disable_magic_css_on_html"])
            self.assertNotIn("split_oversize_image", settings)
            self.assertEqual(settings["image_width_cm"], 15.0)
            self.assertEqual(settings["image_height_cm"], 18.0)
            self.assertEqual(settings["custom_css_path"], "default.css")

    def test_legacy_split_setting_is_removed_when_saved(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "config.json"
            path.write_text(json.dumps({"split_oversize_image": False}), encoding="utf-8")
            with patch.object(app_settings, "CONFIG_FILE", path):
                settings = app_settings.load_config()
                app_settings.save_config(settings)
            self.assertNotIn("split_oversize_image", json.loads(path.read_text(encoding="utf-8")))

    def test_legacy_default_css_path_migrates_only_when_original_is_missing(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            path = root / "config.json"
            new = root / "default.css"
            new.write_text("default", encoding="utf-8")
            with patch.object(app_settings, "APP_DIR", root), patch.object(app_settings, "CONFIG_FILE", path):
                for original in ("", "capture.css", str(root / "capture.css"),
                                 "default.css", str(root / "default.css")):
                    with self.subTest(original=original):
                        path.write_text(json.dumps({"custom_css_path": original}), encoding="utf-8")
                        self.assertEqual(app_settings.load_config()["custom_css_path"], "default.css")
                for old in (root / "capture.css", root / "default.css"):
                    with self.subTest(existing=old.name):
                        old.write_text("custom", encoding="utf-8")
                        path.write_text(json.dumps({"custom_css_path": str(old)}), encoding="utf-8")
                        self.assertEqual(app_settings.load_config()["custom_css_path"], str(old))

    def test_image_dimensions_must_be_finite_positive_numbers(self):
        for value in ("", "abc", 0, -1, "nan", "inf", None):
            with self.subTest(value=value), self.assertRaisesRegex(ValueError, "Max Width"):
                app_settings.image_dimension(value, "Max Width")
        self.assertEqual(app_settings.image_dimension("15.5", "Max Height"), 15.5)

    def test_clear_resets_inputs_and_keeps_payload_and_other_files(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            payload = root / "payload"
            payload.mkdir()
            library = payload / "library.dll"
            library.write_bytes(b"library")
            other = root / "other.txt"
            other.write_text("keep", encoding="utf-8")
            with patch.object(app_settings, "CONFIG_FILE", root / "config.json"), \
                 patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                 patch.object(app_settings, "CASES_FILE", root / "cases.txt"), \
                 patch.object(app_settings, "REMARKS_FILE", root / "remarks.txt"):
                app_settings.save_config({"title": "Saved"})
                app_settings.save_endpoints(["private endpoint"])
                app_settings.save_case_titles(["case"])
                app_settings.save_remarks(["remark"])
                app_settings.clear_app_settings()
                self.assertEqual(app_settings.load_config(), app_settings.DEFAULT_CONFIG)
                self.assertEqual(app_settings.load_endpoints(), [])
                self.assertEqual(app_settings.load_case_titles(), [])
                self.assertEqual(app_settings.load_remarks(), [])
                self.assertEqual(app_settings.ENDPOINTS_FILE.read_bytes(), b"")
                self.assertEqual(app_settings.CASES_FILE.read_bytes(), b"")
                self.assertEqual(app_settings.REMARKS_FILE.read_bytes(), b"")
            self.assertEqual(library.read_bytes(), b"library")
            self.assertEqual(other.read_text(encoding="utf-8"), "keep")


class CssTests(unittest.TestCase):
    def test_css_is_optional_and_validates_file(self):
        with tempfile.TemporaryDirectory() as directory, patch.object(app_settings, "APP_DIR", Path(directory)):
            path = Path(directory) / "style.CSS"
            path.write_text("body { color: red; }", encoding="utf-8")
            self.assertIsNone(app_settings.load_custom_css({"use_custom_css": False, "custom_css_path": "missing.css"}))
            self.assertEqual(app_settings.load_custom_css({"use_custom_css": True, "custom_css_path": "style.CSS"}),
                             "body { color: red; }")
            for name in ("", "style.txt", "missing.css"):
                with self.subTest(name=name), self.assertRaises(ValueError):
                    app_settings.load_custom_css({"use_custom_css": True, "custom_css_path": name})

    def test_styles_after_login_before_reading_entries(self):
        page = Mock()
        page.evaluate.side_effect = [None, None, None, [{"id": "1", "source": "", "type": "x", "values": {}}]]
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        handler = Mock(spec=["NAME", "build_regions"])
        handler.NAME = "example"
        handler.build_regions.return_value = []
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("app.capture.handlers.pick_handler", return_value=handler), \
             patch("playwright.sync_api.sync_playwright"):
            capture.take_screenshots({"manual_login": True, "_custom_css_content": "body { color: red; }"},
                                  "https://example.test", Path(directory), lambda _: None, lambda: None)
        calls = page.method_calls
        style = unittest.mock.call.evaluate(capture.JS_APPLY_CUSTOM_CSS, "body { color: red; }")
        self.assertIn(style, calls)
        self.assertLess(calls.index(style), calls.index(unittest.mock.call.evaluate(capture.JS_LIST_ENTRIES)))
        self.assertGreater(calls.index(style), 2)

    def test_website_css_removed_before_custom_css_when_enabled(self):
        page = Mock()
        page.evaluate.side_effect = [None, None, None, [{"id": "1", "source": "", "type": "x", "values": {}}]]
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        handler = Mock(spec=["NAME", "build_regions"])
        handler.NAME = "example"
        handler.build_regions.return_value = []
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("app.capture.handlers.pick_handler", return_value=handler), \
             patch("playwright.sync_api.sync_playwright"):
            capture.take_screenshots({"manual_login": False, "disable_website_css": True,
                                   "_custom_css_content": "body { color: red; }"},
                                  "https://example.test", Path(directory), lambda _: None)
        calls = page.method_calls
        self.assertLess(calls.index(unittest.mock.call.evaluate(capture.JS_DISABLE_WEBSITE_CSS)),
                        calls.index(unittest.mock.call.evaluate(
                            capture.JS_APPLY_CUSTOM_CSS, "body { color: red; }")))

    def test_magic_css_removal_targets_only_magic_css_markers_in_html(self):
        self.assertTrue(capture.is_html_source("CSS Fadli.html"))
        self.assertTrue(capture.is_html_source("file:///D:/captures/CSS%20Mine.html"))
        self.assertTrue(capture.is_html_source("https://example.test/capture.htm?download=1"))
        self.assertFalse(capture.is_html_source("https://example.test/capture"))
        self.assertNotIn("link[rel~=\"stylesheet\"]", capture.JS_DISABLE_MAGIC_CSS)
        self.assertIn('[data-style-created-by="magicss"]', capture.JS_DISABLE_MAGIC_CSS)
        self.assertIn("#MagiCSS-bookmarklet", capture.JS_DISABLE_MAGIC_CSS)

    def test_magic_css_option_does_not_run_on_non_html_sources(self):
        page = Mock()
        page.evaluate.side_effect = [None, [{"id": "1", "source": "", "type": "x", "values": {}}]]
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        handler = Mock(spec=["NAME", "build_regions"])
        handler.NAME = "example"
        handler.build_regions.return_value = []
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("app.capture.handlers.pick_handler", return_value=handler), \
             patch("playwright.sync_api.sync_playwright"):
            capture.take_screenshots({"manual_login": False, "disable_magic_css_on_html": True},
                                  "https://example.test/capture", Path(directory), lambda _: None)
        self.assertNotIn(unittest.mock.call.evaluate(capture.JS_DISABLE_MAGIC_CSS), page.method_calls)

    def test_magic_css_option_runs_on_html_without_removing_server_css(self):
        page = Mock()
        page.evaluate.side_effect = [None, None, [{"id": "1", "source": "", "type": "x", "values": {}}]]
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        handler = Mock(spec=["NAME", "build_regions"])
        handler.NAME = "example"
        handler.build_regions.return_value = []
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("app.capture.handlers.pick_handler", return_value=handler), \
             patch("playwright.sync_api.sync_playwright"):
            capture.take_screenshots({"manual_login": False, "disable_magic_css_on_html": True},
                                  "CSS Mine.html", Path(directory), lambda _: None)
        self.assertIn(unittest.mock.call.evaluate(capture.JS_DISABLE_MAGIC_CSS), page.method_calls)
        self.assertNotIn(unittest.mock.call.evaluate(capture.JS_DISABLE_WEBSITE_CSS), page.method_calls)


class TocTests(unittest.TestCase):
    def test_toc_update_only_when_enabled(self):
        for enabled in (False, True):
            with self.subTest(enabled=enabled), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                doc = Document()
                table = doc.add_table(rows=3, cols=2)
                table.cell(0, 0).text = "1"
                doc.save(str(root / "template.docx"))
                cfg = {**app_settings.DEFAULT_CONFIG, "template": "template.docx", "title": "Test",
                       "page": 1, "update_toc": enabled}
                with patch.object(pipeline, "APP_DIR", root), \
                     patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                     patch.object(app_settings, "CASES_FILE", root / "cases.txt"), \
                     patch.object(app_settings, "REMARKS_FILE", root / "remarks.txt"), \
                     patch.object(pipeline, "select_case_tables", side_effect=lambda doc, *args: doc.tables), \
                     patch.object(pipeline, "take_screenshots", return_value=([], {})), \
                     patch.object(pipeline, "update_toc_page_numbers") as update:
                    output, _ = pipeline._run_pipeline(cfg, ["one"], lambda _: None, None, {})
                self.assertEqual(update.call_count, int(enabled))
                settings = Document(str(output)).settings._element
                self.assertEqual(settings.find(qn("w:updateFields")) is not None, enabled)


class StopTests(unittest.TestCase):
    def test_stop_does_not_replace_existing_document(self):
        for stage in ("capture", "injection", "toc"):
            with self.subTest(stage=stage), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                doc = Document()
                table = doc.add_table(rows=3, cols=2)
                table.cell(0, 0).text = "1"
                doc.save(str(root / "template.docx"))
                output_dir = root / "Project" / "Test"
                output_dir.mkdir(parents=True)
                output = output_dir / "Hasil UT Test.docx"
                output.write_bytes(b"previous document")
                stop = app_stop.StopController()
                cfg = {**app_settings.DEFAULT_CONFIG, "template": "template.docx", "title": "Test",
                       "page": 1, "update_toc": stage == "toc"}

                def capture(*args):
                    if stage == "capture":
                        stop.request()
                    return [], {}

                def inject(*args):
                    if stage == "injection":
                        stop.request()

                def update(*args):
                    stop.request()

                with patch.object(pipeline, "APP_DIR", root), \
                     patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                     patch.object(app_settings, "CASES_FILE", root / "cases.txt"), \
                     patch.object(app_settings, "REMARKS_FILE", root / "remarks.txt"), \
                     patch.object(pipeline, "select_case_tables", side_effect=lambda doc, *args: doc.tables), \
                     patch.object(pipeline, "take_screenshots", side_effect=capture), \
                     patch.object(pipeline, "inject_images", side_effect=inject), \
                     patch.object(pipeline, "update_toc_page_numbers", side_effect=update), \
                     self.assertRaises(app_stop.StopRequested):
                    pipeline.run_pipeline(cfg, ["one"], lambda _: None, stop=stop)
                self.assertEqual(output.read_bytes(), b"previous document")
                self.assertEqual(list(output_dir.glob(".capture-*.docx")), [])
                self.assertIn("STOPPED", (output_dir / "result.txt").read_text(encoding="utf-8"))

    def test_stop_cannot_be_requested_after_document_is_published(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source, destination = root / "temp.docx", root / "output.docx"
            source.write_bytes(b"complete")
            stop = app_stop.StopController()
            stop.publish(source, destination)
            self.assertFalse(stop.request())
            self.assertEqual(destination.read_bytes(), b"complete")


if __name__ == "__main__":
    unittest.main()
