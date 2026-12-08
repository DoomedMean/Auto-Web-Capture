import runpy
import shutil
import subprocess
import sys
import tempfile
import unittest
from contextlib import ExitStack
from pathlib import Path
from unittest.mock import Mock, patch

import main
from playwright.sync_api import Error as PlaywrightError


class WordStartupTests(unittest.TestCase):
    @patch("main.subprocess.run")
    def test_word_available(self, run):
        run.return_value = subprocess.CompletedProcess([], 0, "", "")
        main.check_word_available()
        self.assertIn("Word.Application", run.call_args.args[0][-1])
        self.assertEqual(run.call_args.kwargs["stdin"], subprocess.DEVNULL)

    @patch("main.subprocess.run")
    def test_word_unavailable_reports_details(self, run):
        run.return_value = subprocess.CompletedProcess([], 1, "", "Class not registered")
        with self.assertRaisesRegex(RuntimeError, "Class not registered"):
            main.check_word_available()

    @patch("main.subprocess.run", side_effect=subprocess.TimeoutExpired("powershell", 60))
    def test_word_check_timeout_is_reported(self, run):
        with self.assertRaisesRegex(RuntimeError, "Microsoft Word"):
            main.check_word_available()

    def test_invalid_standard_handles_are_repaired(self):
        code = """
import ctypes
import subprocess
import sys
import main
from ctypes import wintypes
kernel = ctypes.WinDLL("kernel32", use_last_error=True)
kernel.SetStdHandle.argtypes = [wintypes.DWORD, wintypes.HANDLE]
kernel.SetStdHandle.restype = wintypes.BOOL
for number in (-10, -11, -12):
    assert kernel.SetStdHandle(number, wintypes.HANDLE(-1))
main.ensure_standard_handles()
subprocess.run([sys.executable, "-c", "pass"], check=True, stdout=subprocess.PIPE)
"""
        result = subprocess.run([sys.executable, "-c", code], capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 0, result.stderr.decode(errors="replace"))


class CompiledSettingsTests(unittest.TestCase):
    def test_missing_settings_use_defaults_and_save_outside_distribution(self):
        with tempfile.TemporaryDirectory() as directory:
            config = Path(directory) / "settings" / "config.json"
            endpoints = config.with_name("endpoints.txt")
            cases = config.with_name("cases.txt")
            with patch.object(main, "COMPILED", True), \
                 patch.object(main, "CONFIG_FILE", config), \
                 patch.object(main, "ENDPOINTS_FILE", endpoints), \
                 patch.object(main, "CASES_FILE", cases):
                settings = main.load_config()
                settings["title"] = "Example"
                main.save_config(settings)
                main.save_endpoints(["one.html"])
                main.save_case_titles(["Normal Payment"])
                self.assertEqual(main.load_config()["title"], "Example")
                self.assertEqual(main.load_endpoints(), ["one.html"])
                self.assertEqual(main.load_case_titles(), ["Normal Payment"])


class CliInputTests(unittest.TestCase):
    def test_creates_missing_files_without_changing_existing_files(self):
        with tempfile.TemporaryDirectory() as directory:
            data = Path(directory) / "settings"
            endpoints = data / "endpoints.txt"
            cases = data / "cases.txt"
            with patch.object(main, "ENDPOINTS_FILE", endpoints), patch.object(main, "CASES_FILE", cases):
                main.ensure_cli_input_files()
                self.assertEqual(endpoints.read_bytes(), b"")
                self.assertEqual(cases.read_bytes(), b"")
                endpoints.write_text("one.html\n", encoding="utf-8")
                cases.write_text("Normal Payment\n", encoding="utf-8")
                main.ensure_cli_input_files()
                self.assertEqual(endpoints.read_text(encoding="utf-8"), "one.html\n")
                self.assertEqual(cases.read_text(encoding="utf-8"), "Normal Payment\n")

    def test_creates_only_the_missing_file(self):
        for existing_name in ("endpoints.txt", "cases.txt"):
            with self.subTest(existing_name=existing_name), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                existing = root / existing_name
                existing.write_text("existing\n", encoding="utf-8")
                with patch.object(main, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                     patch.object(main, "CASES_FILE", root / "cases.txt"):
                    main.ensure_cli_input_files()
                self.assertEqual(existing.read_text(encoding="utf-8"), "existing\n")
                missing_name = "cases.txt" if existing_name == "endpoints.txt" else "endpoints.txt"
                self.assertEqual((root / missing_name).read_bytes(), b"")

    def test_cli_creates_files_before_dependency_checks(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            script = root / "main.py"
            shutil.copy2(main.__file__, script)
            failure = subprocess.CompletedProcess([], 1, "", "Word unavailable")
            with patch.object(sys, "argv", [str(script), "--cli"]), \
                 patch("subprocess.run", return_value=failure), \
                 self.assertRaisesRegex(SystemExit, "Word unavailable"):
                runpy.run_path(str(script), run_name="__main__")
            self.assertEqual((root / "endpoints.txt").read_bytes(), b"")
            self.assertEqual((root / "cases.txt").read_bytes(), b"")
            self.assertFalse((root / "case.txt").exists())


class BrowserStartupTests(unittest.TestCase):
    def test_falls_back_to_chrome_if_edge_is_unavailable(self):
        playwright = Mock()
        browser = Mock()
        playwright.chromium.launch.side_effect = [PlaywrightError("Edge missing"), browser]
        self.assertIs(main.launch_installed_browser(playwright, headless=True), browser)
        self.assertEqual(playwright.chromium.launch.call_count, 2)
        self.assertEqual(playwright.chromium.launch.call_args.kwargs["channel"], "chrome")

    def test_reports_both_browser_errors(self):
        playwright = Mock()
        playwright.chromium.launch.side_effect = [PlaywrightError("Edge missing"), PlaywrightError("Chrome missing")]
        with self.assertRaises(RuntimeError) as error:
            main.launch_installed_browser(playwright, headless=True)
        self.assertIn("Edge missing", str(error.exception))
        self.assertIn("Chrome missing", str(error.exception))
        self.assertIn("install or repair", str(error.exception))


class GuiStartupTests(unittest.TestCase):
    def setUp(self):
        stack = ExitStack()
        self.addCleanup(stack.close)
        self.root = stack.enter_context(patch("tkinter.Tk")).return_value
        self.root.winfo_screenwidth.return_value = 1920
        self.root.winfo_screenheight.return_value = 1080
        self.buttons = stack.enter_context(patch("tkinter.ttk.Button"))
        for name in ("Frame", "Label", "Entry", "Checkbutton"):
            stack.enter_context(patch(f"tkinter.ttk.{name}"))
        self.variables = []

        def string_var(**kwargs):
            var = Mock()
            self.variables.append(var)
            return var

        stack.enter_context(patch("tkinter.StringVar", side_effect=string_var))
        stack.enter_context(patch("tkinter.BooleanVar"))
        self.text = stack.enter_context(patch("tkinter.Text"))
        self.dialog = stack.enter_context(patch("tkinter.filedialog.askopenfilename"))
        self.error = stack.enter_context(patch("tkinter.messagebox.showerror"))
        self.thread = stack.enter_context(patch("main.threading.Thread"))
        self.logger = stack.enter_context(patch("main.make_tee")).return_value
        stack.enter_context(patch("main.load_config", return_value=main.DEFAULT_CONFIG))
        stack.enter_context(patch("main.load_endpoints", return_value=[]))
        stack.enter_context(patch("main.load_case_titles", return_value=[]))
        self.word = stack.enter_context(patch("main.check_word_available"))
        self.browser = stack.enter_context(patch("main.check_browser_available"))

    def test_gui_is_shown_while_checks_run_and_enables_capture_afterwards(self):
        main.run_gui()
        self.root.deiconify.assert_called_once()
        self.root.mainloop.assert_called_once()
        capture = self.buttons.call_args_list[-1]
        self.assertEqual(capture.kwargs["state"], "disabled")
        finish = self.root.after.call_args.args[1]
        finish()
        self.buttons.return_value.config.assert_not_called()
        self.thread.call_args.kwargs["target"]()
        finish()
        self.buttons.return_value.config.assert_called_once_with(state="normal")
        self.word.assert_called_once()
        self.browser.assert_called_once()

    def test_gui_is_centered_before_being_shown(self):
        main.run_gui()
        self.root.geometry.assert_called_once_with("800x600+560+240")
        calls = self.root.method_calls
        self.assertLess(calls.index(unittest.mock.call.geometry("800x600+560+240")),
                        calls.index(unittest.mock.call.deiconify()))

    def test_small_screen_starts_at_top_left(self):
        self.root.winfo_screenwidth.return_value = 640
        self.root.winfo_screenheight.return_value = 480
        main.run_gui()
        self.root.geometry.assert_called_once_with("800x600+0+0")

    def test_dependency_errors_are_logged_and_shown(self):
        for failure, title, check in (
            ("Word missing", "Microsoft Word", self.word),
            ("Browser missing", "Browser", self.browser),
        ):
            with self.subTest(title=title):
                check.side_effect = RuntimeError(failure)
                main.run_gui()
                self.thread.call_args.kwargs["target"]()
                self.root.after.call_args.args[1]()
                self.assertIn(f"FAILED: {failure}", self.logger.call_args.args[0])
                self.error.assert_called_with(title, failure, parent=self.root)
                self.root.destroy.assert_called()
                check.side_effect = None

    def test_browse_filters_docx_and_preserves_selection_on_cancel(self):
        main.run_gui()
        browse = self.buttons.call_args_list[0].kwargs["command"]
        template = self.variables[0]
        template.get.return_value = "existing.docx"
        self.dialog.return_value = ""
        browse()
        self.dialog.assert_called_once_with(parent=self.root, filetypes=[("Word documents", "*.docx")])
        template.set.assert_called_once_with("existing.docx")

    def test_gui_saves_case_titles_including_blank_lines(self):
        boxes = [Mock(), Mock(), Mock()]
        self.text.side_effect = boxes
        boxes[0].get.return_value = "one\ntwo\nthree\n"
        boxes[1].get.return_value = "Normal Payment\n\nOther"
        with patch("main.save_config"), patch("main.save_endpoints") as save_endpoints, \
             patch("main.save_case_titles") as save_titles:
            main.run_gui()
            self.variables[2].get.return_value = "1"
            self.variables[3].get.return_value = "13"
            self.buttons.call_args_list[-1].kwargs["command"]()
        save_endpoints.assert_called_once_with(["one", "two", "three"])
        save_titles.assert_called_once_with(["Normal Payment", "", "Other"])


if __name__ == "__main__":
    unittest.main()
