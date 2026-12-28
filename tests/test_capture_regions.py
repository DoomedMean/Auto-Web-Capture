import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from playwright.sync_api import sync_playwright

import main
from app import capture, startup
from app import stop as app_stop


class SoapRegionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.playwright = sync_playwright().start()
        try:
            cls.browser = startup.launch_installed_browser(cls.playwright, headless=True)
        except RuntimeError as exc:
            cls.playwright.stop()
            raise unittest.SkipTest(str(exc))

    @classmethod
    def tearDownClass(cls):
        cls.browser.close()
        cls.playwright.stop()

    def test_magic_css_removal_keeps_regular_stylesheets(self):
        page = self.browser.new_page()
        self.addCleanup(page.close)
        page.set_content("""
        <link id="server-stylesheet" rel="stylesheet" href="https://example.test/site.css">
        <style id="server-inline-css">.server-content { color: red; }</style>
        <div id="MagiCSS-bookmarklet"><button>Magic CSS</button></div>
        <style data-style-created-by="magicss">#MagiCSS-bookmarklet { display: block; }</style>
        <style id="magicss-highlight-by-selector" data-style-created-by="magicss"></style>
        <p class="server-content">Content</p>
        """)

        page.evaluate(capture.JS_DISABLE_MAGIC_CSS)

        self.assertEqual(page.locator("#MagiCSS-bookmarklet").count(), 0)
        self.assertEqual(page.locator('[data-style-created-by="magicss"]').count(), 0)
        self.assertEqual(page.locator("#server-stylesheet").count(), 1)
        self.assertEqual(page.locator("#server-inline-css").count(), 1)
        self.assertEqual(page.locator(".server-content").count(), 1)

    def test_custom_css_overrides_styles_after_the_head(self):
        page = self.browser.new_page()
        self.addCleanup(page.close)
        page.set_content("""
        <head><style>.sample { color: red; }</style></head>
        <body>
          <style>.sample { color: blue; }</style>
          <p class="sample">Content</p>
        </body>
        """)

        page.evaluate(capture.JS_APPLY_CUSTOM_CSS, ".sample { color: green; }")

        self.assertEqual(page.locator(".sample").evaluate(
            "(element) => getComputedStyle(element).color"), "rgb(0, 128, 0)")
        self.assertEqual(page.locator("body > style").count(), 2)

    def test_soap_ends_before_log_and_missing_log_keeps_remaining_raw(self):
        page = self.browser.new_page()
        self.addCleanup(page.close)
        page.set_content("""
        <div class="log-entry"><input type="hidden" id="idRaw_1" value="1">
          <dl><dt>Raw</dt><dd>
            <div class="line">1 LOG: header</div>
            <div class="line">2 SOAP</div>
            <div class="line">3 LOGGER: data</div>
            <div class="line">4 Log: footer</div>
            <div class="line">5 trailing data</div>
          </dd></dl>
        </div>
        """)
        region = page.evaluate(capture.JS_FIND_REGION, ["1", "Raw", "Raw", "SOAP", "LOG"])
        bounds = page.evaluate("""() => {
            const lines = document.querySelectorAll('.line');
            return {top: lines[1].getBoundingClientRect().top + scrollY,
                    bottom: lines[3].getBoundingClientRect().top + scrollY};
        }""")
        self.assertTrue(region["endsBeforeLine"])
        self.assertAlmostEqual(region["y"], bounds["top"])
        self.assertAlmostEqual(region["y"] + region["height"], bounds["bottom"])
        line = page.locator(".line").nth(1).bounding_box()
        self.assertAlmostEqual(region["x"], line["x"])
        self.assertAlmostEqual(region["width"], line["width"])

        page.locator(".line").nth(3).evaluate("el => el.remove()")
        region = page.evaluate(capture.JS_FIND_REGION, ["1", "Raw", "Raw", "SOAP", "LOG"])
        bottom = page.locator("dd").evaluate("el => el.getBoundingClientRect().bottom + scrollY")
        self.assertFalse(region["endsBeforeLine"])
        self.assertAlmostEqual(region["y"] + region["height"], bottom)

    def test_capture_does_not_add_padding_into_log_line(self):
        page = Mock()
        page.evaluate.side_effect = [
            None,
            [{"id": "1", "source": "", "type": "x"}],
            {"x": 0, "y": 100, "width": 200, "height": 120, "endsBeforeLine": True},
        ]
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        handler = SimpleNamespace(NAME="raw", build_regions=lambda entry: [
            ("soap_raw", "Raw", "Raw", "SOAP", "LOG")
        ])
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("app.capture.handlers.pick_handler", return_value=handler), \
             patch("playwright.sync_api.sync_playwright"):
            capture.take_screenshots({"manual_login": False}, "https://example.test",
                                  Path(directory), lambda _: None)
        self.assertEqual(page.screenshot.call_args.kwargs["clip"]["height"], 120)
        self.assertEqual(page.evaluate.call_args.args[1][-2:], ["SOAP", "LOG"])

    def test_tall_capture_is_split_without_gaps_or_oversized_parts(self):
        clip = {"x": 4, "y": 10, "width": 100, "height": 270}
        for points in ([70, 150, 235], []):
            with self.subTest(points=points):
                parts = capture.split_capture_clip(clip, 1, points)
                self.assertEqual(parts[0]["y"], clip["y"])
                self.assertEqual(parts[-1]["y"] + parts[-1]["height"], 280)
                self.assertTrue(all(0 < part["height"] <= 100 for part in parts))
                for previous, following in zip(parts, parts[1:]):
                    self.assertEqual(previous["y"] + previous["height"], following["y"])
        self.assertEqual(capture.split_capture_clip(clip, 1, [70, 150, 235])[0]["height"], 60)
        with self.assertRaisesRegex(ValueError, "Height Image is too small"):
            capture.split_capture_clip(clip, 0.001, [])

    def test_tall_soap_capture_saves_all_split_parts(self):
        page = Mock()
        page.evaluate.side_effect = [
            None,
            [{"id": "1", "source": "", "type": "x"}],
            {"x": 4, "y": 10, "width": 92, "height": 270,
             "endsBeforeLine": True, "breaks": [70, 150, 235]},
        ]
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        handler = SimpleNamespace(NAME="raw", build_regions=lambda entry: [
            ("soap_raw", "Raw", "Raw", "SOAP", "LOG")
        ])
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("app.capture.handlers.pick_handler", return_value=handler), \
             patch("playwright.sync_api.sync_playwright"):
            paths, _ = capture.take_screenshots({"manual_login": False, "_max_image_aspect_ratio": 1},
                                             "https://example.test", Path(directory), lambda _: None)
        clips = [call.kwargs["clip"] for call in page.screenshot.call_args_list]
        self.assertEqual([clip["height"] for clip in clips], [60, 80, 85, 45])
        self.assertTrue(all(f"part{i:02d}" in path.name for i, path in enumerate(paths, 1)))

    def test_stop_during_screenshot_closes_browser(self):
        stop = app_stop.StopController()
        page = Mock()
        page.evaluate.side_effect = [
            None, [{"id": "1", "source": "", "type": "x"}],
            {"x": 4, "y": 10, "width": 92, "height": 270,
             "endsBeforeLine": True, "breaks": []},
        ]
        page.screenshot.side_effect = lambda **kwargs: stop.request()
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        handler = SimpleNamespace(NAME="raw", build_regions=lambda entry: [("soap", "Raw", "Raw", "SOAP", "LOG")])
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("app.capture.handlers.pick_handler", return_value=handler), \
             patch("playwright.sync_api.sync_playwright"), \
             self.assertRaises(app_stop.StopRequested):
            capture.take_screenshots({"manual_login": False, "_max_image_aspect_ratio": 1, "_stop": stop},
                                  "https://example.test", Path(directory), lambda _: None)
        browser.close.assert_called_once()
        self.assertEqual(page.screenshot.call_count, 1)

    def test_readable_stylesheet_wraps_long_fields_and_soap_lines(self):
        page = self.browser.new_page(viewport={"width": 1600, "height": 1000})
        self.addCleanup(page.close)
        long_text = "longValue" * 60
        page.set_content("""
        <div class="log-entry"><dl class="key-value-list">
          <dt>additionalDataPrivate</dt><dd><pre></pre></dd>
          <dt>Raw</dt><dd><div class="syntaxhighlighter"><div class="line">
            <table><tr><td class="number">1</td><td class="content"></td></tr></table>
          </div></div></dd>
        </dl></div>
        """)
        page.locator("pre").evaluate("(el, text) => el.textContent = text", long_text)
        page.locator(".content").evaluate("(el, text) => el.textContent = text", long_text)
        page.add_style_tag(path=str(Path(main.__file__).with_name("default.css")))
        metrics = page.evaluate("""() => {
            const entry = document.querySelector('.log-entry');
            const text = document.querySelector('.content');
            const label = document.querySelector('dt');
            const value = label.nextElementSibling;
            const raw = document.querySelector('.syntaxhighlighter');
            return {width: entry.getBoundingClientRect().width,
                    labelWidth: label.getBoundingClientRect().width,
                    valueWidth: value.getBoundingClientRect().width,
                    rawWidth: raw.getBoundingClientRect().width,
                    font: parseFloat(getComputedStyle(text).fontSize),
                    overflow: [...document.querySelectorAll('dd, pre, .content')]
                      .some(el => el.scrollWidth > el.clientWidth + 1)};
        }""")
        self.assertFalse(metrics["overflow"])
        self.assertGreaterEqual(metrics["labelWidth"], 330)
        self.assertGreater(metrics["valueWidth"], 800)
        self.assertGreater(metrics["rawWidth"], 1100)
        self.assertGreater(metrics["rawWidth"], metrics["valueWidth"])
        self.assertGreaterEqual(metrics["font"] * (15 / 2.54 * 72) / (metrics["width"] + 8), 7)
        self.assertEqual(page.locator(".content").text_content(), long_text)

    def test_soap_reference_line_fits_without_wrapping_and_uses_reference_colors(self):
        page = self.browser.new_page(viewport={"width": 1600, "height": 1000})
        self.addCleanup(page.close)
        page.set_content("""
        <div class="log-entry"><dl class="key-value-list"><dt>Raw</dt><dd>
        <div class="syntaxhighlighter"><div class="line alt2"><table><tr>
        <td class="number">29</td><td class="content"><code>        retrievalReferenceNumber  (0x03000000) = </code><code class="keyword">(string)</code><code> (len:20) </code><code class="string">"ABCDEFGHIJKLMNOPQRST"</code></td></tr></table></div></div></dd></dl></div>
        """)
        page.add_style_tag(path=str(Path(main.__file__).with_name("default.css")))
        metrics = page.locator(".content").evaluate("""el => ({
            height: el.getBoundingClientRect().height,
            lineHeight: parseFloat(getComputedStyle(el).lineHeight),
            color: getComputedStyle(el.querySelector('.string')).color,
            border: getComputedStyle(el.previousElementSibling).borderRightColor
        })""")
        self.assertLess(metrics["height"], metrics["lineHeight"] * 1.5)
        self.assertEqual(metrics["color"], "rgb(0, 0, 255)")
        self.assertEqual(metrics["border"], "rgb(108, 205, 115)")


if __name__ == "__main__":
    unittest.main()
