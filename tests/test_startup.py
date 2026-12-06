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
            with patch.object(main, "COMPILED", True), \
                 patch.object(main, "CONFIG_FILE", config), \
                 patch.object(main, "ENDPOINTS_FILE", endpoints):
                settings = main.load_config()
                settings["title"] = "Example"
                main.save_config(settings)
                main.save_endpoints(["one.html"])
                self.assertEqual(main.load_config()["title"], "Example")
                self.assertEqual(main.load_endpoints(), ["one.html"])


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
        self.buttons = stack.enter_context(patch("tkinter.ttk.Button"))
        for name in ("Frame", "Label", "Entry", "Checkbutton"):
            stack.enter_context(patch(f"tkinter.ttk.{name}"))
        self.variables = []

        def string_var(**kwargs):
            var = Mock()
            self.variables.append(var)
            return var

        stack.enter_context(patch("tkinter.StringVar", side_effect=string_var))
        for name in ("BooleanVar", "Text"):
            stack.enter_context(patch(f"tkinter.{name}"))
        self.dialog = stack.enter_context(patch("tkinter.filedialog.askopenfilename"))
        self.error = stack.enter_context(patch("tkinter.messagebox.showerror"))
        self.thread = stack.enter_context(patch("main.threading.Thread"))
        self.logger = stack.enter_context(patch("main.make_tee")).return_value
        stack.enter_context(patch("main.load_config", return_value=main.DEFAULT_CONFIG))
        stack.enter_context(patch("main.load_endpoints", return_value=[]))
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


if __name__ == "__main__":
    unittest.main()
