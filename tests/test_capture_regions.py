import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from playwright.sync_api import sync_playwright

import main
import handlers
from app import capture, startup
from app import stop as app_stop


class ReferenceExtractionTests(unittest.TestCase):
    def run_capture(self, first_type, first_rrn, response_rrns, skip_first_response=False):
        labels = ["Id", "Corellation Id", "SEQUENCE_NUMBER", "!code", "TLBPNM",
                  "TLXUFD", "FILLER", "isF2code"]
        entries = [
            {"id": "1", "type": first_type, "dir": "I", "source": "", "labels": labels,
             "values": {"retrievalReferenceNumber": first_rrn}},
        ]
        entries.extend(
            {"id": str(index + 2), "type": "dsp-abcs-response", "dir": "O",
             "source": "FDS" if skip_first_response and index == 0 else "", "labels": labels,
             "values": {"dspRetrievalReferenceNumber": rrn}}
            for index, rrn in enumerate(response_rrns)
        )
        page = Mock()
        page.evaluate.side_effect = lambda script, *args: (
            entries if script == capture.JS_LIST_ENTRIES else
            {"x": 4, "y": 10, "width": 100, "height": 20, "endsBeforeLine": False}
            if script == capture.JS_FIND_REGION else None
        )
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("playwright.sync_api.sync_playwright"):
            return capture.take_screenshots({"manual_login": False, "skip_sources": ["FDS"]},
                                            "https://example.test", Path(directory), lambda _: None)

    def test_bds_first_request_uses_all_dsp_regions_and_first_available_response_rrn(self):
        paths, data = self.run_capture("dsp-abcs-request", "", ["", "  123  ", "456"])
        self.assertEqual(data["reff"], "123")
        self.assertEqual([path.name.split("_", 3)[-1] for path in paths[:3]],
                         ["part1.png", "part2.png", "part3.png"])
        self.assertTrue(all("dsp-abcs-request" in path.name for path in paths[:3]))

    def test_first_rrn_takes_precedence_and_skipped_responses_are_ignored(self):
        _, data = self.run_capture("dsp-abcs-request", "incoming", ["response"])
        self.assertEqual(data["reff"], "incoming")
        _, data = self.run_capture("dsp-abcs-request", "", ["skipped", "kept"], True)
        self.assertEqual(data["reff"], "kept")

    def test_non_bds_does_not_use_dsp_response_and_missing_bds_rrn_remains_empty(self):
        paths, data = self.run_capture("iso-8583-qris", "", ["response"])
        self.assertEqual(data["reff"], "")
        self.assertEqual(paths[0].name, "01_1_incoming_detail.png")
        _, data = self.run_capture("dsp-abcs-request", "", ["", ""])
        self.assertEqual(data["reff"], "")


class HandlerSelectionTests(unittest.TestCase):
    def test_first_and_other_entries_keep_their_capture_boundaries(self):
        entry = {"type": "http://*", "dir": "I", "index": 0, "count": 2,
                 "labels": ["Id", "Corellation Id", "Raw", "!code"]}
        handler = handlers.pick_handler(entry)
        self.assertIs(handler, handlers.other)
        self.assertEqual(handler.build_regions(entry), [("detail", "Id", "!code")])
        entry["labels"].remove("!code")
        self.assertEqual(handler.build_regions(entry), [("detail", "Id", None)])
        entry["index"] = 1
        self.assertIs(handlers.pick_handler(entry), handlers.other_raw)
        entry["labels"].remove("Raw")
        self.assertIs(handlers.pick_handler(entry), handlers.other)
        self.assertEqual(handler.build_regions(entry), [("header", "Id", None)])
        entry["labels"].append("!code")
        self.assertEqual(handler.build_regions(entry), [("header", "Id", "!code")])

    def test_first_dsp_request_keeps_its_specific_handler(self):
        entry = {"type": "dsp-abcs-request", "dir": "I", "index": 0, "count": 1,
                 "labels": ["Id", "Corellation Id", "!code"]}
        self.assertIs(handlers.pick_handler(entry), handlers.dsp_abcs_request)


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

    def test_other_missing_code_captures_to_end_of_entry(self):
        page = self.browser.new_page()
        self.addCleanup(page.close)
        page.set_content("""
        <div class="log-entry" style="padding-bottom: 20px"><input type="hidden" id="idRaw_1" value="1">
          <dl><dt>Id</dt><dd>1</dd><dt>Corellation Id</dt><dd>2</dd>
            <dt>Last field</dt><dd>last value</dd></dl>
        </div>
        <div class="log-entry"><input type="hidden" id="idRaw_2" value="2">Next entry</div>
        """)
        entry = page.evaluate(capture.JS_LIST_ENTRIES)[0]
        entry["index"] = 0
        _, start, end = handlers.other.build_regions(entry)[0]
        region = page.evaluate(capture.JS_FIND_REGION, ["1", start, end, None, None])
        bottom = page.locator(".log-entry").first.bounding_box()
        self.assertAlmostEqual(region["y"] + region["height"], bottom["y"] + bottom["height"])
        self.assertGreater(region["y"] + region["height"],
                           page.locator("dt", has_text="Last field").bounding_box()["y"])
        missing = page.evaluate(capture.JS_FIND_REGION, ["1", "Id", "!missing", None, None])
        self.assertEqual(missing["error"], "End label not found in ID 1: !missing")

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

    def test_raw_format_detects_xmlnsc_and_captures_until_log(self):
        page = self.browser.new_page()
        self.addCleanup(page.close)
        page.set_content("""
        <div class="log-entry"><input type="hidden" id="idRaw_1" value="1">
          <dl><dt>Raw</dt><dd>
            <div class="line">1 HEADER</div>
            <div class="line">2 XMLNSCExtra</div>
            <div class="line">3 xmlnsc (0x01000000)</div>
            <div class="line">4 payload</div>
            <div class="line">5 LOG: footer</div>
          </dd></dl>
        </div>
        """)
        entry = page.evaluate(capture.JS_LIST_ENTRIES)[0]
        self.assertEqual(entry["raw_format"], "XMLNSC")
        self.assertEqual(handlers.other_raw.build_regions(entry)[1],
                         ("xmlnsc_raw", "Raw", "Raw", "XMLNSC", "LOG"))
        region = page.evaluate(capture.JS_FIND_REGION, ["1", "Raw", "Raw", "XMLNSC", "LOG"])
        lines = page.locator(".line")
        self.assertAlmostEqual(region["y"], lines.nth(2).bounding_box()["y"])
        self.assertAlmostEqual(region["y"] + region["height"], lines.nth(4).bounding_box()["y"])
        self.assertTrue(region["endsBeforeLine"])

    def test_capture_does_not_add_padding_into_log_line(self):
        page = Mock()
        page.evaluate.side_effect = [
            None,
            [{"id": "1", "source": "", "type": "x", "values": {}}],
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

    def test_capture_does_not_add_padding_past_entry_when_code_is_missing(self):
        page = Mock()
        page.evaluate.side_effect = [
            None,
            [{"id": "1", "source": "", "type": "x", "dir": "I", "values": {},
              "labels": ["Id", "Corellation Id"]}],
            {"x": 0, "y": 100, "width": 200, "height": 120, "endsBeforeLine": False},
        ]
        browser = Mock()
        browser.new_context.return_value.new_page.return_value = page
        with tempfile.TemporaryDirectory() as directory, \
             patch("app.capture.launch_installed_browser", return_value=browser), \
             patch("playwright.sync_api.sync_playwright"):
            capture.take_screenshots({"manual_login": False}, "https://example.test",
                                     Path(directory), lambda _: None)
        clip = page.screenshot.call_args.kwargs["clip"]
        self.assertEqual(clip["y"] + clip["height"], 220)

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
            [{"id": "1", "source": "", "type": "x", "values": {}}],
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
            None, [{"id": "1", "source": "", "type": "x", "values": {}}],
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

    def test_website_enhancement_enlarges_text_without_changing_colors_or_clipping(self):
        page = self.browser.new_page(viewport={"width": 1600, "height": 1000})
        self.addCleanup(page.close)
        page.set_content("""
        <style>
          .log-entry { width: 1200px; background: #f9f9f9; color: #123456; font: 12px Arial; }
          .key-value-list { display: grid; grid-template-columns: 300px minmax(0, 1fr); }
          .key-value-list dt { color: #345678; }
          .key-value-list pre { width: 100%; font-size: 12px; }
          .syntaxhighlighter, .syntaxhighlighter div, .syntaxhighlighter code,
          .syntaxhighlighter table, .syntaxhighlighter td {
            font: normal 1em/1.1 Consolas, monospace !important;
          }
          .syntaxhighlighter .line table { width: auto !important; }
          .syntaxhighlighter .line .number { width: 3em !important; color: #aaa; }
          .syntaxhighlighter .no-wrap .line .content { white-space: pre !important; }
          .syntaxhighlighter .string { color: blue; }
        </style>
        <div class="log-entry"><dl class="key-value-list">
          <dt></dt><dd><pre></pre></dd>
        </dl><div class="syntaxhighlighter"><div class="lines no-wrap"><div class="line">
          <table><tr><td class="number">1</td><td class="content"><code class="string"></code></td></tr></table>
        </div></div></div></div>
        """)
        long_text = "longValue" * 60
        page.locator("dt").evaluate("(el, text) => el.textContent = text", long_text)
        page.locator("pre").evaluate("(el, text) => el.textContent = text", long_text)
        page.locator(".string").evaluate("(el, text) => el.textContent = text", long_text)
        properties = """() => Object.fromEntries(
          ['.log-entry', 'dt', 'dd', '.string'].map(selector => {
            const style = getComputedStyle(document.querySelector(selector));
            return [selector, [style.color, style.backgroundColor, style.fontFamily]];
          }))"""
        before = page.evaluate(properties)
        page.add_style_tag(path=str(Path(main.__file__).with_name("enhance-website.css")))
        self.assertEqual(page.evaluate(properties), before)
        metrics = page.evaluate("""() => {
          const entry = document.querySelector('.log-entry');
          const label = document.querySelector('dt');
          const content = document.querySelector('.content');
          const line = document.querySelector('.line');
          return {
            labelFont: parseFloat(getComputedStyle(label).fontSize),
            rawFont: parseFloat(getComputedStyle(content).fontSize),
            entryWidth: entry.getBoundingClientRect().width,
            rawWidth: line.getBoundingClientRect().width,
            overflow: [...document.querySelectorAll('dt, dd, pre, .content')]
              .some(el => el.scrollWidth > el.clientWidth + 1),
            lineOutside: content.getBoundingClientRect().right > line.getBoundingClientRect().right + 1
          };
        }""")
        self.assertGreaterEqual(metrics["labelFont"] * (15 / 2.54 * 72) / (metrics["entryWidth"] + 8), 8)
        self.assertGreaterEqual(metrics["rawFont"] * (15 / 2.54 * 72) / (metrics["rawWidth"] + 8), 7)
        self.assertFalse(metrics["overflow"])
        self.assertFalse(metrics["lineOutside"])
        self.assertEqual(page.locator(".string").text_content(), long_text)

    def test_website_enhancement_wraps_long_plain_values_in_table_layout(self):
        page = self.browser.new_page(viewport={"width": 1600, "height": 1000})
        self.addCleanup(page.close)
        page.set_content("""
        <style>
          .log-entry { background: #f9f9f9; color: #123456; font: 12px Arial; }
          .key-value-list { display: grid; grid-template-columns: minmax(300px, auto) 1fr; }
          .key-value-list dd { margin: 0; color: #345678; }
        </style>
        <table width="100%"><tr><td><div class="log-entry"><dl class="key-value-list">
          <dt>additionalDataPrivate</dt><dd></dd>
        </dl></div></td></tr></table>
        """)
        long_text = "longValue" * 100
        value = page.locator("dd")
        value.evaluate("(el, text) => el.textContent = text", long_text)
        original_style = value.evaluate("""el => {
          const style = getComputedStyle(el);
          return [style.color, style.backgroundColor, style.fontFamily];
        }""")
        page.add_style_tag(path=str(Path(main.__file__).with_name("enhance-website.css")))
        metrics = page.evaluate("""() => {
          const entry = document.querySelector('.log-entry');
          const value = document.querySelector('dd');
          const style = getComputedStyle(value);
          return {
            entryWidth: entry.getBoundingClientRect().width,
            overflow: value.scrollWidth > value.clientWidth + 1,
            fontSize: parseFloat(style.fontSize),
            style: [style.color, style.backgroundColor, style.fontFamily]
          };
        }""")
        self.assertLessEqual(metrics["entryWidth"], 1600)
        self.assertFalse(metrics["overflow"])
        self.assertEqual(metrics["fontSize"], 28)
        self.assertEqual(metrics["style"], original_style)
        self.assertEqual(value.text_content(), long_text)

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
