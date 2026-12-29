import builtins
import runpy
import shutil
import subprocess
import sys
import tempfile
import unittest
from contextlib import ExitStack
from copy import deepcopy
from pathlib import Path
from unittest.mock import Mock, patch

import main
from app import gui, pipeline, startup
from app import settings as app_settings
from playwright.sync_api import Error as PlaywrightError


class StartupLogTests(unittest.TestCase):
    def test_application_directory_remains_next_to_entry_point(self):
        root = Path(main.__file__).resolve().parent
        self.assertEqual(startup.APP_DIR, root)
        self.assertEqual(app_settings.CONFIG_FILE.parent, root)

    def test_compiled_application_directory_uses_executable_location(self):
        with tempfile.TemporaryDirectory() as directory:
            executable = Path(directory) / "AutoWebCapture.exe"
            module = {"__file__": startup.__file__, "__compiled__": True}
            with patch.object(sys, "argv", [str(executable)]):
                code = compile(Path(startup.__file__).read_bytes(), startup.__file__, "exec")
                exec(code, module)
            self.assertEqual(module["APP_DIR"], executable.parent)

    def test_unhandled_gui_startup_error_is_logged_and_shown(self):
        with tempfile.TemporaryDirectory() as directory:
            script = Path(directory) / "main.py"
            shutil.copy2(main.__file__, script)
            with patch.object(sys, "argv", [str(script)]), \
                 patch.object(startup, "APP_DIR", script.parent), \
                 patch("tkinter.Tk", side_effect=RuntimeError("GUI failed")), \
                 patch("ctypes.windll.user32.MessageBoxW") as message_box, \
                 self.assertRaisesRegex(RuntimeError, "GUI failed"):
                runpy.run_path(str(script), run_name="__main__")
            output = (script.parent / "startup.log").read_text(encoding="utf-8")
            self.assertIn("START Auto Web Capture", output)
            self.assertIn("FAILED: GUI failed", output)
            self.assertIn("Traceback", output)
            self.assertIn("GUI failed", message_box.call_args.args[1])

    def test_import_failure_is_logged(self):
        original_import = builtins.__import__

        def import_with_failure(name, *args, **kwargs):
            if name == "docx":
                raise ImportError("docx unavailable")
            return original_import(name, *args, **kwargs)

        with tempfile.TemporaryDirectory() as directory:
            script = Path(directory) / "main.py"
            shutil.copy2(main.__file__, script)
            with patch.dict(sys.modules), \
                 patch.object(sys, "argv", [str(script)]), \
                 patch.object(startup, "APP_DIR", script.parent), \
                 patch("builtins.__import__", side_effect=import_with_failure), \
                 patch("ctypes.windll.user32.MessageBoxW"), \
                 self.assertRaisesRegex(ImportError, "docx unavailable"):
                sys.modules.pop("app.pipeline", None)
                runpy.run_path(str(script), run_name="__main__")
            output = (script.parent / "startup.log").read_text(encoding="utf-8")
            self.assertIn("START Auto Web Capture", output)
            self.assertIn("FAILED: docx unavailable", output)
            self.assertIn("Traceback", output)


class WordStartupTests(unittest.TestCase):
    @patch("app.startup.subprocess.run")
    def test_word_available(self, run):
        run.return_value = subprocess.CompletedProcess([], 0, "", "")
        startup.check_word_available()
        self.assertIn("Word.Application", run.call_args.args[0][-1])
        self.assertEqual(run.call_args.kwargs["stdin"], subprocess.DEVNULL)

    @patch("app.startup.subprocess.run")
    def test_word_unavailable_reports_details(self, run):
        run.return_value = subprocess.CompletedProcess([], 1, "", "Class not registered")
        with self.assertRaisesRegex(RuntimeError, "Class not registered"):
            startup.check_word_available()

    @patch("app.startup.subprocess.run", side_effect=subprocess.TimeoutExpired("powershell", 60))
    def test_word_check_timeout_is_reported(self, run):
        with self.assertRaisesRegex(RuntimeError, "Microsoft Word"):
            startup.check_word_available()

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
            remarks = config.with_name("remarks.txt")
            with patch.object(app_settings, "COMPILED", True), \
                 patch.object(app_settings, "CONFIG_FILE", config), \
                 patch.object(app_settings, "ENDPOINTS_FILE", endpoints), \
                 patch.object(app_settings, "CASES_FILE", cases), \
                 patch.object(app_settings, "REMARKS_FILE", remarks):
                settings = app_settings.load_config()
                settings["title"] = "Example"
                app_settings.save_config(settings)
                app_settings.save_endpoints(["one.html"])
                app_settings.save_case_titles(["Normal Payment"])
                app_settings.save_remarks(["Remark"])
                self.assertEqual(app_settings.load_config()["title"], "Example")
                self.assertEqual(app_settings.load_endpoints(), ["one.html"])
                self.assertEqual(app_settings.load_case_titles(), ["Normal Payment"])
                self.assertEqual(app_settings.load_remarks(), ["Remark"])


class CliInputTests(unittest.TestCase):
    def test_creates_missing_files_without_changing_existing_files(self):
        with tempfile.TemporaryDirectory() as directory:
            data = Path(directory) / "settings"
            endpoints = data / "endpoints.txt"
            cases = data / "cases.txt"
            remarks = data / "remarks.txt"
            with patch.object(app_settings, "ENDPOINTS_FILE", endpoints), patch.object(app_settings, "CASES_FILE", cases), \
                 patch.object(app_settings, "REMARKS_FILE", remarks):
                app_settings.ensure_cli_input_files()
                self.assertEqual(endpoints.read_bytes(), b"")
                self.assertEqual(cases.read_bytes(), b"")
                self.assertEqual(remarks.read_bytes(), b"")
                endpoints.write_text("one.html\n", encoding="utf-8")
                cases.write_text("Normal Payment\n", encoding="utf-8")
                remarks.write_text("Remark\n", encoding="utf-8")
                app_settings.ensure_cli_input_files()
                self.assertEqual(endpoints.read_text(encoding="utf-8"), "one.html\n")
                self.assertEqual(cases.read_text(encoding="utf-8"), "Normal Payment\n")
                self.assertEqual(remarks.read_text(encoding="utf-8"), "Remark\n")

    def test_creates_only_the_missing_file(self):
        for existing_name in ("endpoints.txt", "cases.txt", "remarks.txt"):
            with self.subTest(existing_name=existing_name), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                existing = root / existing_name
                existing.write_text("existing\n", encoding="utf-8")
                with patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                     patch.object(app_settings, "CASES_FILE", root / "cases.txt"), \
                     patch.object(app_settings, "REMARKS_FILE", root / "remarks.txt"):
                    app_settings.ensure_cli_input_files()
                self.assertEqual(existing.read_text(encoding="utf-8"), "existing\n")
                for missing_name in {"endpoints.txt", "cases.txt", "remarks.txt"} - {existing_name}:
                    self.assertEqual((root / missing_name).read_bytes(), b"")

    def test_cli_creates_files_before_dependency_checks(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            script = root / "main.py"
            shutil.copy2(main.__file__, script)
            failure = subprocess.CompletedProcess([], 1, "", "Word unavailable")
            with patch.object(sys, "argv", [str(script), "--cli"]), \
                 patch.object(startup, "APP_DIR", root), \
                 patch.object(pipeline, "APP_DIR", root), \
                 patch.object(app_settings, "ENDPOINTS_FILE", root / "endpoints.txt"), \
                 patch.object(app_settings, "CASES_FILE", root / "cases.txt"), \
                 patch.object(app_settings, "REMARKS_FILE", root / "remarks.txt"), \
                 patch("subprocess.run", return_value=failure), \
                 self.assertRaisesRegex(SystemExit, "Word unavailable"):
                runpy.run_path(str(script), run_name="__main__")
            self.assertEqual((root / "endpoints.txt").read_bytes(), b"")
            self.assertEqual((root / "cases.txt").read_bytes(), b"")
            self.assertEqual((root / "remarks.txt").read_bytes(), b"")
            self.assertFalse((root / "case.txt").exists())


class BrowserStartupTests(unittest.TestCase):
    def test_uses_chrome_first_when_available(self):
        playwright = Mock()
        browser = Mock()
        playwright.chromium.launch.return_value = browser
        self.assertIs(startup.launch_installed_browser(playwright, headless=True), browser)
        playwright.chromium.launch.assert_called_once_with(channel="chrome", headless=True)

    def test_falls_back_to_edge_if_chrome_is_unavailable(self):
        playwright = Mock()
        browser = Mock()
        playwright.chromium.launch.side_effect = [PlaywrightError("Chrome missing"), browser]
        self.assertIs(startup.launch_installed_browser(playwright, headless=True), browser)
        self.assertEqual(playwright.chromium.launch.call_count, 2)
        self.assertEqual(playwright.chromium.launch.call_args_list[0].kwargs["channel"], "chrome")
        self.assertEqual(playwright.chromium.launch.call_args_list[1].kwargs["channel"], "msedge")

    def test_reports_both_browser_errors(self):
        playwright = Mock()
        playwright.chromium.launch.side_effect = [PlaywrightError("Chrome missing"), PlaywrightError("Edge missing")]
        with self.assertRaises(RuntimeError) as error:
            startup.launch_installed_browser(playwright, headless=True)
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
        self.canvas = stack.enter_context(patch("tkinter.Canvas"))
        self.scrollbar = stack.enter_context(patch("tkinter.ttk.Scrollbar"))
        for name in ("Frame", "Label"):
            stack.enter_context(patch(f"tkinter.ttk.{name}"))
        stack.enter_context(patch("tkinter.font.nametofont"))
        self.entries = stack.enter_context(patch("tkinter.ttk.Entry"))
        self.checkbuttons = stack.enter_context(patch("tkinter.ttk.Checkbutton"))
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
        self.thread = stack.enter_context(patch("app.gui.threading.Thread"))
        self.logger = stack.enter_context(patch("app.gui.make_tee")).return_value
        self.startup_log = stack.enter_context(patch("app.gui.log_startup"))
        stack.enter_context(patch("app.gui.load_config", side_effect=lambda: deepcopy(app_settings.DEFAULT_CONFIG)))
        stack.enter_context(patch("app.gui.load_endpoints", return_value=[]))
        stack.enter_context(patch("app.gui.load_case_titles", return_value=[]))
        stack.enter_context(patch("app.gui.load_remarks", return_value=[]))
        self.save_remarks = stack.enter_context(patch("app.gui.save_remarks"))
        self.word = stack.enter_context(patch("app.gui.check_word_available"))
        self.browser = stack.enter_context(patch("app.gui.check_browser_available"))

    def button(self, text):
        return next(call for call in self.buttons.call_args_list if call.kwargs.get("text") == text)

    def test_gui_is_shown_while_checks_run_and_enables_capture_afterwards(self):
        gui.run_gui()
        self.root.deiconify.assert_called_once()
        self.root.mainloop.assert_called_once()
        self.root.iconbitmap.assert_called_once_with(str(Path(main.__file__).resolve().with_name("app.ico")))
        capture = self.button("Capture & Inject into Word")
        self.assertEqual(capture.kwargs["state"], "disabled")
        finish = self.root.after.call_args.args[1]
        finish()
        self.buttons.return_value.config.assert_not_called()
        self.thread.call_args.kwargs["target"]()
        finish()
        self.buttons.return_value.config.assert_called_once_with(state="normal")
        self.word.assert_called_once()
        self.browser.assert_called_once()
        self.startup_log.assert_called_once_with("READY: Microsoft Word and browser checks passed")

    def test_gui_is_centered_before_being_shown(self):
        gui.run_gui()
        self.root.geometry.assert_called_once_with("800x510+560+285")
        calls = self.root.method_calls
        self.assertLess(calls.index(unittest.mock.call.geometry("800x510+560+285")),
                        calls.index(unittest.mock.call.deiconify()))

    def test_small_screen_starts_at_top_left(self):
        self.root.winfo_screenwidth.return_value = 640
        self.root.winfo_screenheight.return_value = 480
        gui.run_gui()
        self.root.geometry.assert_called_once_with("800x510+0+0")

    def test_dependency_errors_are_logged_and_shown(self):
        for failure, title, check in (
            ("Word missing", "Microsoft Word", self.word),
            ("Browser missing", "Browser", self.browser),
        ):
            with self.subTest(title=title):
                check.side_effect = RuntimeError(failure)
                gui.run_gui()
                self.thread.call_args.kwargs["target"]()
                self.root.after.call_args.args[1]()
                self.assertIn(f"FAILED: {failure}", self.logger.call_args.args[0])
                self.assertIn(f"FAILED: {failure}", self.startup_log.call_args.args[0])
                self.error.assert_called_with(title, failure, parent=self.root)
                self.root.destroy.assert_called()
                check.side_effect = None

    def test_startup_log_write_failure_is_shown(self):
        self.startup_log.side_effect = OSError("permission denied")
        gui.run_gui()
        self.thread.call_args.kwargs["target"]()
        self.root.after.call_args.args[1]()
        self.error.assert_called_with("Error", "Could not write startup.log: permission denied", parent=self.root)
        self.root.destroy.assert_called_once()

    def test_browse_filters_docx_and_preserves_selection_on_cancel(self):
        gui.run_gui()
        browse = self.buttons.call_args_list[0].kwargs["command"]
        template = self.variables[0]
        template.get.return_value = "existing.docx"
        self.dialog.return_value = ""
        browse()
        self.dialog.assert_called_once_with(parent=self.root, filetypes=[("Word documents", "*.docx")])
        template.set.assert_called_once_with("existing.docx")

    def test_css_browse_filters_and_saves_selection(self):
        with patch("app.gui.save_config") as save:
            gui.run_gui()
            self.dialog.return_value = "style.css"
            self.buttons.call_args_list[1].kwargs["command"]()
        self.dialog.assert_called_with(parent=self.root, filetypes=[("CSS files", "*.css")])
        self.variables[5].set.assert_called_once_with("style.css")
        save.assert_called_once()

    def test_css_controls_follow_checkbox_and_preserve_path(self):
        booleans = [Mock() for _ in range(6)]
        booleans[2].get.return_value = False
        with patch("tkinter.BooleanVar", side_effect=booleans), patch("app.gui.save_config"):
            gui.run_gui()
            self.entries.return_value.state.assert_called_with(["disabled"])
            self.buttons.return_value.state.assert_called_with(["disabled"])
            booleans[2].get.return_value = True
            self.checkbuttons.call_args_list[1].kwargs["command"]()
            self.entries.return_value.state.assert_called_with(["!disabled"])
            self.buttons.return_value.state.assert_called_with(["!disabled"])
            self.variables[5].set.assert_not_called()

    def test_window_scrollbar_supports_mouse_wheel_without_hijacking_text(self):
        gui.run_gui()
        self.scrollbar.assert_called_once_with(self.root, orient="vertical",
                                               command=self.canvas.return_value.yview)
        scroll = self.root.bind_all.call_args.args[1]
        event = Mock(delta=-120)
        event.widget.winfo_class.return_value = "TLabel"
        scroll(event)
        self.canvas.return_value.yview_scroll.assert_called_once_with(1, "units")
        event.widget.winfo_class.return_value = "Text"
        scroll(event)
        self.canvas.return_value.yview_scroll.assert_called_once()

    def test_open_project_folder_uses_current_title_and_reports_errors(self):
        with tempfile.TemporaryDirectory() as directory, \
             patch.object(gui, "APP_DIR", Path(directory)), \
             patch("app.gui.os.startfile") as startfile, \
             patch("tkinter.messagebox.showinfo") as info:
            gui.run_gui()
            open_folder = self.button("Open project folder").kwargs["command"]
            title = self.variables[1]
            title.get.return_value = "  "
            open_folder()
            self.assertIn("title", info.call_args.args[1])
            startfile.assert_not_called()

            title.get.return_value = "  Example: test  "
            folder = Path(directory) / "Project" / "Example_ test"
            open_folder()
            self.assertIn(str(folder), info.call_args.args[1])
            self.assertFalse(folder.exists())
            startfile.assert_not_called()

            folder.mkdir(parents=True)
            open_folder()
            startfile.assert_called_once_with(str(folder))
            startfile.side_effect = OSError("Access denied")
            open_folder()
            self.error.assert_called_once_with("Open project folder",
                                               "Could not open project folder: Access denied",
                                               parent=self.root)

    def test_details_toggle_persists_visibility(self):
        booleans = [Mock() for _ in range(6)]
        booleans[3].get.side_effect = [False, False, False, True]
        with patch("tkinter.BooleanVar", side_effect=booleans), patch("app.gui.save_config") as save:
            gui.run_gui()
            self.buttons.call_args_list[2].kwargs["command"]()
        booleans[3].set.assert_called_once_with(True)
        self.assertTrue(save.call_args.args[0]["show_details"])
        self.root.geometry.assert_called_with(f"{self.root.winfo_width()}x660")

    def test_website_css_checkbox_is_persisted_and_manual_login_is_hidden(self):
        booleans = [Mock() for _ in range(6)]
        booleans[4].get.return_value = True
        with patch("tkinter.BooleanVar", side_effect=booleans), patch("app.gui.save_config") as save:
            gui.run_gui()
            self.checkbuttons.call_args_list[2].kwargs["command"]()
        self.assertTrue(save.call_args.args[0]["disable_website_css"])
        labels = [call.kwargs["text"] for call in self.checkbuttons.call_args_list]
        self.assertIn("Disable website CSS", labels)
        self.assertFalse(any("Visible browser" in label for label in labels))

    def test_checkboxes_use_two_columns_and_two_rows(self):
        gui.run_gui()
        positions = [(call.kwargs["row"], call.kwargs["column"])
                     for call in self.checkbuttons.return_value.grid.call_args_list]
        self.assertEqual(positions, [(0, 0), (0, 1), (1, 0), (1, 1)])

    def test_magic_css_checkbox_is_persisted_separately(self):
        booleans = [Mock() for _ in range(6)]
        booleans[5].get.return_value = True
        with patch("tkinter.BooleanVar", side_effect=booleans), patch("app.gui.save_config") as save:
            gui.run_gui()
            self.checkbuttons.call_args_list[3].kwargs["command"]()
        self.assertTrue(save.call_args.args[0]["disable_magic_css_on_html"])
        labels = [call.kwargs["text"] for call in self.checkbuttons.call_args_list]
        self.assertIn("Disable Magic CSS from HTML", labels)

    def test_image_dimensions_are_saved_and_split_checkbox_is_removed(self):
        with patch("app.gui.save_config") as save:
            gui.run_gui()
            labels = [call.kwargs["text"] for call in self.checkbuttons.call_args_list]
            self.assertNotIn("Split oversize image", labels)
            self.variables[3].get.return_value = "15"
            self.entries.return_value.bind.call_args_list[0].args[1](None)
            self.assertEqual(save.call_args.args[0]["image_width_cm"], 15)
            self.variables[4].get.return_value = "20"
            self.entries.return_value.bind.call_args_list[1].args[1](None)
            self.assertEqual(save.call_args.args[0]["image_height_cm"], 20)
            previous_calls = save.call_count
            self.variables[4].get.return_value = "nan"
            self.entries.return_value.bind.call_args_list[1].args[1](None)
            self.assertEqual(save.call_count, previous_calls)
            self.error.assert_called()

    def test_gui_saves_case_titles_and_remarks_including_blank_lines(self):
        boxes = [Mock(), Mock(), Mock(), Mock()]
        self.text.side_effect = boxes
        boxes[0].get.return_value = "one\ntwo\nthree\n"
        boxes[1].get.return_value = "Normal Payment\n\nOther"
        boxes[2].get.return_value = "  Transaksi berhasil dengan reff: (#RRN) TEST saja  \n\nThird"
        with patch("app.gui.save_config"), patch("app.gui.save_endpoints") as save_endpoints, \
             patch("app.gui.save_case_titles") as save_titles:
            gui.run_gui()
            self.variables[2].get.return_value = "1"
            self.variables[3].get.return_value = "13"
            self.variables[4].get.return_value = "18"
            self.button("Capture & Inject into Word").kwargs["command"]()
        save_endpoints.assert_called_once_with(["one", "two", "three"])
        save_titles.assert_called_once_with(["Normal Payment", "", "Other"])
        self.save_remarks.assert_called_once_with(["  Transaksi berhasil dengan reff: (#RRN) TEST saja  ", "", "Third"])

    def test_remark_placeholder_is_not_saved_and_returns_after_clear(self):
        boxes = [Mock(), Mock(), Mock(), Mock()]
        self.text.side_effect = boxes
        for box in boxes:
            box.get.return_value = ""
        with patch("app.gui.save_config"), patch("app.gui.save_endpoints"), \
             patch("app.gui.save_case_titles"), patch("app.gui.clear_app_settings"), \
             patch("tkinter.messagebox.askyesno", return_value=True), \
             patch("tkinter.messagebox.showinfo"):
            gui.run_gui()
            self.variables[2].get.return_value = "1"
            self.variables[3].get.return_value = "13"
            self.variables[4].get.return_value = "18"
            example = "Transaksi dengan reff: (#RRN)"
            boxes[2].insert.assert_any_call("1.0", example, "placeholder")
            capture = self.button("Capture & Inject into Word").kwargs["command"]
            capture()
            self.save_remarks.assert_called_with([])
            focus_in = next(call.args[1] for call in boxes[2].bind.call_args_list
                            if call.args[0] == "<FocusIn>")
            focus_in(None)
            boxes[2].delete.assert_called_with("1.0", "end")
            boxes[2].get.return_value = "Custom (RRN)"
            capture()
            self.save_remarks.assert_called_with(["Custom (RRN)"])
            boxes[2].get.return_value = ""
            self.button("Clear cache").kwargs["command"]()
            self.assertEqual(boxes[2].insert.call_args.args, ("1.0", example, "placeholder"))
            capture()
            self.save_remarks.assert_called_with([])

    def test_loading_indicator_stops_after_capture_success_or_error(self):
        boxes = [Mock(), Mock(), Mock(), Mock()]
        self.text.side_effect = boxes
        boxes[0].get.return_value = "one"
        boxes[1].get.return_value = "Case"
        boxes[2].get.return_value = ""
        with patch("app.gui.save_config"), patch("app.gui.save_endpoints"), \
             patch("app.gui.save_case_titles"), patch("app.gui.run_pipeline") as pipeline, \
             patch("tkinter.ttk.Label") as labels, patch("tkinter.messagebox.showinfo"), \
             patch("tkinter.messagebox.showerror"):
            gui.run_gui()
            self.variables[2].get.return_value = "1"
            self.variables[3].get.return_value = "13"
            self.variables[4].get.return_value = "18"
            capture = self.button("Capture & Inject into Word").kwargs["command"]
            for failure in (None, RuntimeError("capture failed")):
                pipeline.side_effect = failure
                capture()
                labels.return_value.config.assert_called_with(text="|")
                self.thread.call_args.kwargs["target"]()
                self.root.after.call_args.args[1]()
                self.root.after_cancel.assert_called()
                labels.return_value.pack_forget.assert_called()

    def test_stop_confirmation_and_safe_completion(self):
        boxes = [Mock(), Mock(), Mock(), Mock()]
        self.text.side_effect = boxes
        boxes[0].get.return_value = "one"
        boxes[1].get.return_value = "Case"
        boxes[2].get.return_value = ""
        with patch("app.gui.save_config"), patch("app.gui.save_endpoints"), \
             patch("app.gui.save_case_titles"), patch("app.gui.run_pipeline") as pipeline, \
             patch("tkinter.messagebox.askyesno", side_effect=[False, True]) as confirm, \
             patch("tkinter.messagebox.showinfo") as info:
            gui.run_gui()
            self.root.title.assert_called_once_with("Auto Web Capture v1.2")
            self.assertEqual(self.button("Stop").kwargs["state"], "disabled")
            self.variables[2].get.return_value = "1"
            self.variables[3].get.return_value = "15"
            self.variables[4].get.return_value = "18"
            self.button("Capture & Inject into Word").kwargs["command"]()
            stop_button = self.button("Stop").kwargs["command"]
            stop_button()
            stop_button()
            self.assertEqual(confirm.call_count, 2)
            self.assertIn("file can be corrupt", confirm.call_args.args[1])
            pipeline.side_effect = lambda *args: args[-1].check()
            self.thread.call_args.kwargs["target"]()
            self.root.after.call_args.args[1]()
            self.assertEqual(info.call_args.args[0], "Stopped")
            self.buttons.return_value.config.assert_any_call(state="disabled")
            self.buttons.return_value.config.assert_any_call(state="normal")


if __name__ == "__main__":
    unittest.main()
