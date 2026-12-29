import os
import subprocess
import sys
import traceback
from datetime import datetime
from pathlib import Path

APP_VERSION = "1.2"
COMPILED = "__compiled__" in globals()
APP_DIR = Path(sys.argv[0]).resolve().parent if COMPILED else Path(__file__).resolve().parent.parent


def log_startup(message):
    with (APP_DIR / "startup.log").open("a", encoding="utf-8") as log_file:
        log_file.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} {message}\n")


def report_startup_failure(exc):
    message = f"Application startup failed: {exc}"
    try:
        log_startup(f"FAILED: {exc}\n{traceback.format_exc()}")
    except OSError as log_exc:
        message += f"\n\nCould not write startup.log: {log_exc}"
    if "--cli" not in sys.argv and os.name == "nt":
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, message, "Auto Web Capture", 0x10)


def ensure_standard_handles():
    """Provide valid standard handles when Windows starts the GUI without a console."""
    import ctypes
    import msvcrt
    from ctypes import wintypes

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.GetStdHandle.argtypes = [wintypes.DWORD]
    kernel32.GetStdHandle.restype = wintypes.HANDLE
    kernel32.GetHandleInformation.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
    kernel32.GetHandleInformation.restype = wintypes.BOOL
    kernel32.SetStdHandle.argtypes = [wintypes.DWORD, wintypes.HANDLE]
    kernel32.SetStdHandle.restype = wintypes.BOOL
    for number, name, mode in ((-10, "stdin", "r"), (-11, "stdout", "w"), (-12, "stderr", "w")):
        handle = kernel32.GetStdHandle(number)
        flags = wintypes.DWORD()
        if not handle or handle == ctypes.c_void_p(-1).value or not kernel32.GetHandleInformation(handle, ctypes.byref(flags)):
            stream = open(os.devnull, mode)
            if not kernel32.SetStdHandle(number, msvcrt.get_osfhandle(stream.fileno())):
                stream.close()
                raise ctypes.WinError(ctypes.get_last_error())
            setattr(sys, name, stream)


def check_word_available():
    """Verify that Word's COM automation can start before opening the application."""
    script = r"""
$ErrorActionPreference = 'Stop'
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $word) {
        $word.Quit()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
    }
}
"""
    try:
        completed = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
            stdin=subprocess.DEVNULL, capture_output=True, text=True, timeout=60, check=False,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise RuntimeError(f"Could not start Microsoft Word: {exc}") from exc
    if completed.returncode != 0:
        detail = completed.stderr.strip() or completed.stdout.strip() or f"exit code {completed.returncode}"
        raise RuntimeError(
            "Microsoft Word desktop is unavailable or could not be started. "
            f"Check your Word installation. Details: {detail}"
        )


def launch_installed_browser(playwright, headless):
    """Launch Chrome or Edge and report why neither browser could be started."""
    from playwright.sync_api import Error as PlaywrightError

    errors = []
    for channel, name in (("chrome", "Google Chrome"), ("msedge", "Microsoft Edge")):
        try:
            return playwright.chromium.launch(channel=channel, headless=headless)
        except PlaywrightError as exc:
            detail = str(exc).splitlines()
            errors.append(f"{name}: {detail[0] if detail else 'Browser launch failed'}")
    raise RuntimeError(
        "Google Chrome or Microsoft Edge is not installed or could not be started. "
        "Please install or repair one of these browsers.\n" + "\n".join(errors)
    )


def check_browser_available():
    """Check that an installed browser can start before opening the application."""
    from playwright.sync_api import Error as PlaywrightError, sync_playwright

    try:
        with sync_playwright() as playwright:
            browser = launch_installed_browser(playwright, headless=True)
            browser.close()
    except PlaywrightError as exc:
        raise RuntimeError(f"Could not start browser automation: {exc}") from exc
