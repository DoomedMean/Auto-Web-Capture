"""
Auto Web Capture
================
1. Opens a log page (live URL or a saved .html file) in a browser (Playwright).
2. Takes screenshots of regions "from field A to field B" of a given log entry (by ID).
3. Saves every screenshot into ONE folder (next to the Word template / Source).
4. Injects the screenshots into the Word template / Source at the chosen page and
   saves the result as "Hasil UT <Title>.docx" in the SAME folder as the template.

Run:  python main.py          (GUI)
      python main.py --cli    (no GUI, uses config.json)

Files:
    main.py      - browser capture, Word injection, GUI/CLI (this file)
    config.json  - settings (template, title, page, ...); template file sits next to it
    endpoints.txt - one endpoint per line; endpoint N -> case N after the start page
    cases.txt      - one case title per line, in endpoint order
    remarks.txt    - one optional remark per endpoint, in endpoint order
    handlers/    - one capture function per file, called from main.py

Page layout assumed by the capture logic (MWUI dlog.do page):
    <div class="log-entry">
        <input type="hidden" id="idRaw_N" value="<ID>">
        <dl><dt>Label</dt><dd>value</dd> ... <dt>Raw</dt><dd>SOAP raw</dd></dl>
    </div>
Every log entry on the page is handed to a capture function in the `handlers/`
folder (incoming_first, dsp_abcs_request, dsp_abcs_response, other, other_raw).
The function decides which "from label -> to label" regions are screenshotted.
See handlers/__init__.py to add a new one.
"""
import io
import json
import math
import os
import re
import shutil
import sys
import subprocess
import tempfile
import threading
import traceback
from contextlib import ExitStack
from copy import deepcopy
from datetime import datetime
from pathlib import Path
from queue import Empty, Queue
from urllib.parse import unquote, urlsplit

APP_VERSION = "1.1"
COMPILED = "__compiled__" in globals()
APP_DIR = Path(sys.argv[0] if COMPILED else __file__).resolve().parent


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


if __name__ == "__main__":
    try:
        log_startup(f"START Auto Web Capture v{APP_VERSION}")
    except OSError as exc:
        report_startup_failure(exc)
        raise

try:
    from docx import Document
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_BREAK
    from docx.shared import Cm, Pt
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from PIL import Image

    import handlers
    DATA_DIR = Path(os.environ["LOCALAPPDATA"]) / "AutoWebCapture" if COMPILED else APP_DIR
except Exception as exc:
    if __name__ == "__main__":
        report_startup_failure(exc)
    raise

CONFIG_FILE = DATA_DIR / "config.json"
ENDPOINTS_FILE = DATA_DIR / "endpoints.txt"
CASES_FILE = DATA_DIR / "cases.txt"
REMARKS_FILE = DATA_DIR / "remarks.txt"
DEFAULT_CONFIG = {
    "template": "", "title": "", "page": 4, "image_width_cm": 15.0,
    "image_height_cm": 18.0,
    "manual_login": False, "skip_sources": ["FDS"],
    "show_details": False, "custom_css_path": "default.css", "update_toc": False,
    "use_custom_css": False, "disable_website_css": False,
    "disable_magic_css_on_html": False,
}


class StopRequested(Exception):
    """The user requested a safe stop before publishing the document."""


class StopController:
    def __init__(self):
        self.event = threading.Event()
        self.lock = threading.Lock()
        self.committed = False

    def request(self):
        with self.lock:
            if self.committed:
                return False
            self.event.set()
            return True

    def check(self):
        if self.event.is_set():
            raise StopRequested("Capture stopped by user.")

    def publish(self, source, destination):
        with self.lock:
            self.check()
            os.replace(source, destination)
            self.committed = True


def check_stop(stop):
    if stop is not None:
        stop.check()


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


def load_config():
    """Read config.json (template, title, page, ...)."""
    if not CONFIG_FILE.exists():
        if COMPILED:
            return {**DEFAULT_CONFIG, "skip_sources": DEFAULT_CONFIG["skip_sources"].copy()}
        raise FileNotFoundError(f'File "{CONFIG_FILE.name}" not found, please put it in {APP_DIR}')
    try:
        settings = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        settings.pop("split_oversize_image", None)
        css_name = settings.get("custom_css_path")
        if css_name == "":
            settings["custom_css_path"] = DEFAULT_CONFIG["custom_css_path"]
        elif isinstance(css_name, str):
            css_path = Path(css_name)
            if not css_path.is_absolute():
                css_path = APP_DIR / css_path
            new_default = APP_DIR / DEFAULT_CONFIG["custom_css_path"]
            old_defaults = (APP_DIR / "capture.css", APP_DIR / "default.css")
            if (any(css_path.resolve() == old.resolve() for old in old_defaults)
                    and not css_path.exists() and new_default.is_file()):
                settings["custom_css_path"] = DEFAULT_CONFIG["custom_css_path"]
        return {**deepcopy(DEFAULT_CONFIG), **settings}
    except json.JSONDecodeError as exc:
        raise ValueError(f"{CONFIG_FILE.name} is not valid JSON: {exc.msg} (line {exc.lineno}, column {exc.colno})")


def save_config(cfg):
    CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
    CONFIG_FILE.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")


def ensure_cli_input_files():
    """Create missing CLI input files without modifying existing ones."""
    for path in (ENDPOINTS_FILE, CASES_FILE, REMARKS_FILE):
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            with path.open("x", encoding="utf-8"):
                pass
        except FileExistsError:
            if not path.is_file():
                raise


def load_endpoints():
    """Read endpoints.txt: one source per line, blank lines ignored."""
    if not ENDPOINTS_FILE.exists():
        return []
    return [l.strip() for l in ENDPOINTS_FILE.read_text(encoding="utf-8").splitlines() if l.strip()]


def save_endpoints(endpoints):
    ENDPOINTS_FILE.parent.mkdir(parents=True, exist_ok=True)
    ENDPOINTS_FILE.write_text("\n".join(endpoints) + ("\n" if endpoints else ""), encoding="utf-8")


def load_case_titles():
    """Read case titles, retaining blank lines to keep endpoint positions aligned."""
    if not CASES_FILE.exists():
        return []
    return [line.strip() for line in CASES_FILE.read_text(encoding="utf-8").splitlines()]


def save_case_titles(titles):
    CASES_FILE.parent.mkdir(parents=True, exist_ok=True)
    CASES_FILE.write_text("\n".join(titles) + ("\n" if titles else ""), encoding="utf-8")


def load_remarks():
    if not REMARKS_FILE.exists():
        return []
    return REMARKS_FILE.read_text(encoding="utf-8").splitlines()


def save_remarks(remarks):
    REMARKS_FILE.parent.mkdir(parents=True, exist_ok=True)
    REMARKS_FILE.write_text("\n".join(remarks) + ("\n" if remarks else ""), encoding="utf-8")


def clear_app_settings():
    """Reset user settings and input lists without touching the application payload."""
    save_config(deepcopy(DEFAULT_CONFIG))
    save_endpoints([])
    save_case_titles([])
    save_remarks([])


def load_custom_css(cfg):
    if not cfg.get("use_custom_css", False):
        return None
    css_name = cfg.get("custom_css_path", "").strip()
    if not css_name:
        raise ValueError("Select a CSS file when Use custom CSS is enabled.")
    css_path = Path(css_name)
    if css_path.suffix.lower() != ".css":
        raise ValueError("Custom CSS must be a .css file.")
    if not css_path.is_absolute():
        css_path = APP_DIR / css_path
    try:
        return css_path.read_text(encoding="utf-8")
    except (OSError, UnicodeError) as exc:
        raise ValueError(f"Could not read custom CSS '{css_path}': {exc}") from exc


def image_dimension(value, label):
    try:
        dimension = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{label} must be a positive number.") from exc
    if not math.isfinite(dimension) or dimension <= 0:
        raise ValueError(f"{label} must be a positive number.")
    return dimension


def safe_name(text):
    """Make text safe for a Windows file/folder name."""
    return re.sub(r'[<>:"/\\|?*]+', "_", text).strip() or "untitled"


def output_filename(title):
    """Build the Word filename without repeating an existing 'Hasil UT' prefix."""
    file_title = re.sub(r"^Hasil UT(?:\s+|$)", "", title.strip(), flags=re.IGNORECASE).strip()
    return f"Hasil UT {safe_name(file_title)}.docx" if file_title else "Hasil UT.docx"


# ----------------------------------------------------------------------------
# Part 1: screenshots
# ----------------------------------------------------------------------------
# JS run inside the page: returns the absolute clip rectangle of a step.
JS_FIND_REGION = """
([id, start, end, fromLine, beforeLine]) => {
    const txt = e => e.textContent.replace(/\\u00a0/g, ' ').trim();
    // 1. find the log entry that contains the hidden input with this ID
    const input = [...document.querySelectorAll('input[type=hidden]')]
        .find(i => i.id.startsWith('idRaw_') && i.value.trim() === id);
    if (!input) return {error: 'ID not found on page: ' + id};
    const entry = input.closest('.log-entry') || input.parentElement;
    // 2. find the <dt> labels inside that entry (exact text match, first hit)
    const dts = [...entry.querySelectorAll('dt')];
    const dtStart = dts.find(d => txt(d) === start);
    const dtEnd = dts.find(d => txt(d) === end);
    if (!dtStart) return {error: 'Start label not found in ID ' + id + ': ' + start};
    if (!dtEnd) return {error: 'End label not found in ID ' + id + ': ' + end};
    const ddEnd = dtEnd.nextElementSibling || dtEnd;
    // 3. region = top of start label ... bottom of end value, full entry width
    let top = dtStart.getBoundingClientRect().top;
    let horizontal = entry.getBoundingClientRect();
    // optional: start at the code line that begins with `fromLine` (ex. "SOAP") inside the start value
    const lines = [...(dtStart.nextElementSibling || dtStart).querySelectorAll('.line')];
    let startIndex = -1;
    if (fromLine) {
        startIndex = lines.findIndex(l => txt(l).replace(/\\s+/g, ' ').replace(/^\\d+\\s*/, '').startsWith(fromLine));
        const line = lines[startIndex];
        if (!line) return {error: 'Line starting with "' + fromLine + '" not found in ID ' + id};
        top = line.getBoundingClientRect().top;
        horizontal = line.getBoundingClientRect();
    }
    const endLine = beforeLine && lines.slice(startIndex + 1).find(l => {
        const text = txt(l).replace(/\\s+/g, ' ').replace(/^\\d+\\s*/, '').toUpperCase();
        const marker = beforeLine.toUpperCase();
        return text === marker || text.startsWith(marker + ':') || text.startsWith(marker + ' ');
    });
    const bottom = endLine ? endLine.getBoundingClientRect().top : ddEnd.getBoundingClientRect().bottom;
    const sx = window.scrollX, sy = window.scrollY;
    const breaks = [...entry.querySelectorAll('dt, .line')]
        .map(el => el.getBoundingClientRect().top)
        .filter(y => y > top && y < bottom)
        .map(y => y + sy);
    return {
        x: horizontal.left + sx, y: top + sy,
        width: horizontal.width, height: (bottom - top), endsBeforeLine: !!endLine,
        breaks,
    };
}
"""


# JS run inside the page: lists all log entries (id, Type, Dir, Source and every <dt> label).
JS_LIST_ENTRIES = """
() => {
    const txt = e => e.textContent.replace(/\\u00a0/g, ' ').replace(/\\s+/g, ' ').trim();
    return [...document.querySelectorAll('.log-entry')].map(entry => {
        const input = entry.querySelector('input[type=hidden][id^=idRaw_]');
        const dts = [...entry.querySelectorAll('dt')];
        const val = label => {                       // value (<dd>) of a label
            const dt = dts.find(d => txt(d) === label);
            return dt && dt.nextElementSibling ? txt(dt.nextElementSibling) : '';
        };
        return {id: input ? input.value.trim() : '', type: val('Type'), dir: val('Dir'),
                source: val('Source'),
                labels: dts.map(txt),
                values: Object.fromEntries(dts.map(d => [txt(d), val(txt(d))]))};
    }).filter(e => e.id);
}
"""

JS_DISABLE_WEBSITE_CSS = """
() => {
    document.querySelectorAll('style, link[rel~="stylesheet"]').forEach(el => el.remove());
    document.querySelectorAll('[style]').forEach(el => el.removeAttribute('style'));
    document.adoptedStyleSheets = [];
}
"""

JS_DISABLE_MAGIC_CSS = """
() => {
    document.querySelectorAll(
        '#MagiCSS-bookmarklet, #magicss-highlight-by-selector, [data-style-created-by="magicss"]'
    ).forEach(el => el.remove());
}
"""

JS_APPLY_CUSTOM_CSS = """
css => {
    const style = document.createElement('style');
    style.textContent = css;
    (document.body || document.head).appendChild(style);
}
"""


def is_html_source(source):
    """Return whether a local path or URL points to an HTML file."""
    if re.match(r"^\w+://", source):
        path = unquote(urlsplit(source).path)
    else:
        path = source
    return Path(path).suffix.lower() in (".html", ".htm")


def split_capture_clip(clip, max_aspect_ratio, breakpoints):
    """Split a tall capture at available row boundaries without dropping pixels."""
    if max_aspect_ratio is None:
        return [clip]
    max_height = clip["width"] * max_aspect_ratio
    if max_height < 1:
        raise ValueError("Height Image is too small for this capture. Increase Height Image or decrease Width Image.")
    end = clip["y"] + clip["height"]
    start = clip["y"]
    parts = []
    while end - start > max_height:
        limit = start + max_height
        candidates = [point for point in breakpoints if start + 1 <= point <= limit]
        boundary = max(candidates) if candidates else limit
        parts.append({**clip, "y": start, "height": boundary - start})
        start = boundary
    if end > start:
        parts.append({**clip, "y": start, "height": end - start})
    return parts


def take_screenshots(cfg, source, out_dir, log, ask_login=None):
    """Capture every log entry of one endpoint (source) into out_dir. Returns PNG paths in order."""
    from playwright.sync_api import sync_playwright

    stop = cfg.get("_stop")
    check_stop(stop)
    source = source.strip()
    # local file path -> file:// URL
    if re.match(r"^\w+://", source):
        url = source
    else:
        source_path = Path(source)
        if COMPILED and not source_path.is_absolute():
            source_path = APP_DIR / source_path
        url = source_path.resolve().as_uri()
    out_dir.mkdir(parents=True, exist_ok=True)
    for old in out_dir.glob("*.png"):   # remove screenshots of a previous run so none are stale
        old.unlink()
    paths = []

    with sync_playwright() as pw, ExitStack() as cleanup:
        browser = launch_installed_browser(pw, headless=not cfg["manual_login"])
        cleanup.callback(browser.close)
        check_stop(stop)

        # device_scale_factor=2 -> sharper screenshots
        context = browser.new_context(viewport={"width": 1600, "height": 1000}, device_scale_factor=2)
        page = context.new_page()
        log(f"Opening {url}")
        try:
            page.goto(url, wait_until="load")
        except Exception as exc:
            check_stop(stop)
            raise RuntimeError(f"cannot be reached ({str(exc).splitlines()[0]})")
        check_stop(stop)
        # the page has <meta refresh> that sends you to the login page; disable it
        page.evaluate("document.querySelectorAll('meta[http-equiv=refresh]').forEach(m => m.remove())")

        if cfg["manual_login"] and ask_login:
            ask_login()  # user logs in / navigates, then confirms
            page.evaluate("document.querySelectorAll('meta[http-equiv=refresh]').forEach(m => m.remove())")

        if cfg.get("disable_website_css", False):
            page.evaluate(JS_DISABLE_WEBSITE_CSS)
            log("Disabled website CSS.")

        if cfg.get("disable_magic_css_on_html", False) and is_html_source(source):
            page.evaluate(JS_DISABLE_MAGIC_CSS)
            log("Removed Magic CSS UI and styles from HTML.")

        if cfg.get("_custom_css_content") is not None:
            page.evaluate(JS_APPLY_CUSTOM_CSS, cfg["_custom_css_content"])
            log("Applied custom CSS.")

        # list every log entry on the page (in page order) with its Type and labels
        entries = page.evaluate(JS_LIST_ENTRIES)
        # entries whose Source contains a skip word (ex. FDS) are not captured at all
        skip = [s.upper() for s in cfg.get("skip_sources", []) if s.strip()]
        for e in entries:
            if any(s in e["source"].upper() for s in skip):
                log(f"ID {e['id']} source '{e['source']}' skipped (no screenshot)")
        entries = [e for e in entries if not any(s in e["source"].upper() for s in skip)]
        if not entries:
            raise RuntimeError("No log entries found on the page (check the IDs filter)")
        for pos, e in enumerate(entries):   # role (first/last) is relative to the captured entries
            e["index"], e["count"] = pos, len(entries)

        shot_no = 0
        data = {}   # values extracted by handlers (ex. {"reff": "674885421270"})
        for e in entries:
            check_stop(stop)
            handler = handlers.pick_handler(e)            # incoming / outgoing / by type / other
            log(f"ID {e['id']} type '{e['type']}' -> handler {handler.NAME}")
            if hasattr(handler, "extract"):               # optional: handler pulls values for Word
                data.update(handler.extract(e))
            for region in handler.build_regions(e):
                check_stop(stop)
                suffix, start, end = region[:3]
                from_line = region[3] if len(region) > 3 else None   # optional 4th item: start at this code line
                before_line = region[4] if len(region) > 4 else None
                region = page.evaluate(JS_FIND_REGION, [e["id"], start, end, from_line, before_line])
                if "error" in region:
                    raise RuntimeError(f"ID {e['id']} ({handler.NAME}): {region['error']}")
                # small padding so borders are not cut (no top padding when starting at a code line)
                pad_top = 0 if from_line else 4
                clip = {
                    "x": max(region["x"] - 4, 0), "y": max(region["y"] - pad_top, 0),
                    "width": region["width"] + 8,
                    "height": region["height"] + pad_top + (0 if region["endsBeforeLine"] else 4),
                }
                parts = split_capture_clip(clip, cfg.get("_max_image_aspect_ratio"), region.get("breaks", []))
                for part_no, part in enumerate(parts, 1):
                    check_stop(stop)
                    shot_no += 1
                    part_suffix = f"{suffix}_part{part_no:02d}" if len(parts) > 1 else suffix
                    target = out_dir / (safe_name(f"{shot_no:02d}_{e['id']}_{handler.NAME}_{part_suffix}") + ".png")
                    page.screenshot(path=str(target), clip=part, full_page=True)
                    check_stop(stop)
                    log(f"  saved {target.name}")
                    paths.append(target)
    return paths, data


# ----------------------------------------------------------------------------
# Part 2: Word injection
# ----------------------------------------------------------------------------
W_BR = qn("w:br")
W_TYPE = qn("w:type")


def replace_in_paragraph(par, old, new):
    """Replace text inside a paragraph even if Word split it across several runs."""
    if old not in par.text:
        return
    for run in par.runs:                      # easy case: inside a single run
        if old in run.text:
            run.text = run.text.replace(old, new)
            return
    full = par.text.replace(old, new)         # hard case: merge into first run
    par.runs[0].text = full
    for run in par.runs[1:]:
        run.text = ""


def apply_title(doc, title, out_name):
    """Put the user title into the cover page, info table and file name fields."""
    def pars():
        yield from doc.paragraphs
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    yield from cell.paragraphs
    for p in pars():
        if p.text.strip() == "Judul":                    # big cover title
            replace_in_paragraph(p, "Judul", title)
        replace_in_paragraph(p, "judulLengkap", title)   # info table (project / application)
        replace_in_paragraph(p, "Hasil UT Judul.docx", out_name)   # cover "Nama File"
        replace_in_paragraph(p, "(xxxxxxxxx.docx)", out_name)      # info table file name


def enable_field_updates_on_open(doc):
    """Ask Word to refresh fields such as the table of contents when opening the document."""
    settings = doc.settings._element
    update_fields = settings.find(qn("w:updateFields"))
    if update_fields is None:
        update_fields = OxmlElement("w:updateFields")
        settings.append(update_fields)
    update_fields.set(qn("w:val"), "true")


def update_toc_page_numbers(docx_path, log):
    """Use Microsoft Word to repaginate the document and refresh every table of contents."""
    script = r"""
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {
    $path = $env:AUTO_WEB_CAPTURE_DOCX_PATH
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($path, $false, $false, $false)
    $doc.Repaginate()
    $count = $doc.TablesOfContents.Count
    if ($count -eq 0) {
        throw 'No table of contents was found in the generated document.'
    }
    for ($i = 1; $i -le $count; $i++) {
        [void]$doc.TablesOfContents.Item($i).Update()
    }
    $doc.Repaginate()
    for ($i = 1; $i -le $count; $i++) {
        [void]$doc.TablesOfContents.Item($i).UpdatePageNumbers()
    }
    $doc.Save()
    Write-Output ("UPDATED_TOC_COUNT=" + $count)
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $doc) {
        try { $doc.Close() } catch { [Console]::Error.WriteLine("Could not close Word document: " + $_.Exception.Message) }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc) } catch { [Console]::Error.WriteLine("Could not release Word document: " + $_.Exception.Message) }
    }
    if ($null -ne $word) {
        try { $word.Quit() } catch { [Console]::Error.WriteLine("Could not quit Word: " + $_.Exception.Message) }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch { [Console]::Error.WriteLine("Could not release Word: " + $_.Exception.Message) }
    }
}
"""
    log("Updating table-of-contents page numbers in Microsoft Word...")
    env = os.environ.copy()
    env["AUTO_WEB_CAPTURE_DOCX_PATH"] = str(docx_path)
    try:
        completed = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=180,
            env=env,
            check=False,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        log(f"TOC update failed: {exc}")
        raise RuntimeError(f"Could not update the table of contents in Word: {exc}") from exc

    output = completed.stdout.strip()
    error = completed.stderr.strip()
    if completed.returncode != 0:
        detail = error or output or f"PowerShell exited with code {completed.returncode}"
        log(f"TOC update failed: {detail}")
        raise RuntimeError(f"Could not update the table of contents in Word: {detail}")

    marker = "UPDATED_TOC_COUNT="
    count_line = next((line for line in output.splitlines() if line.startswith(marker)), None)
    if count_line is None:
        detail = error or output or "Word did not report an update result"
        log(f"TOC update failed: {detail}")
        raise RuntimeError(f"Could not verify the table-of-contents update: {detail}")
    if error:
        log(f"Word update warning: {error}")
    log(f"TOC updated in Word: refreshed page numbers in {count_line[len(marker):]} table(s).")


def case_row(tbl):
    """
    Row index holding the case number ("1", "1.1", "1.1.1", etc.), or None.
    Two layouts exist: with a header row (case number in row 1, 4 rows)
    and compact (case number in row 0, 3 rows: title / result / expected).
    """
    n = len(tbl.rows)
    if n >= 3 and re.fullmatch(r"\d+(?:\.\d+)*", tbl.cell(0, 0).text.strip()):
        return 0
    if n >= 4 and re.fullmatch(r"\d+(?:\.\d+)*", tbl.cell(1, 0).text.strip()):
        return 1
    return None


def word_page_layout(docx_path, log):
    """Read displayed page numbers and top-level table positions from Word."""
    script = r"""
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($env:AUTO_WEB_CAPTURE_DOCX_PATH, $false, $true, $false)
    [void]$doc.Repaginate()
    $pages = @()
    $count = $doc.ComputeStatistics(2)
    for ($i = 1; $i -le $count; $i++) {
        $position = $doc.GoTo(1, 1, $i)
        $pages += [int]$position.Information(1)
    }
    $tables = @()
    foreach ($table in $doc.Tables) {
        if ($table.NestingLevel -ne 1) { continue }
        $start = $doc.Range($table.Range.Start, $table.Range.Start)
        $end = $doc.Range($table.Range.End - 1, $table.Range.End - 1)
        $tables += [pscustomobject]@{
            start = [int]$start.Information(3)
            end = [int]$end.Information(3)
        }
    }
    ConvertTo-Json -InputObject @{ pages = $pages; tables = $tables } -Depth 3 -Compress
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $doc) {
        try { $doc.Close([ref]0) } catch { [Console]::Error.WriteLine("Could not close Word document: " + $_.Exception.Message) }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc) } catch { [Console]::Error.WriteLine("Could not release Word document: " + $_.Exception.Message) }
    }
    if ($null -ne $word) {
        try { $word.Quit([ref]0) } catch { [Console]::Error.WriteLine("Could not quit Word: " + $_.Exception.Message) }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) } catch { [Console]::Error.WriteLine("Could not release Word: " + $_.Exception.Message) }
    }
}
"""
    log("Reading page numbers and case positions in Microsoft Word...")
    env = os.environ.copy()
    env["AUTO_WEB_CAPTURE_DOCX_PATH"] = str(docx_path)
    try:
        completed = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
            stdin=subprocess.DEVNULL, capture_output=True, text=True, timeout=180,
            env=env, check=False, creationflags=subprocess.CREATE_NO_WINDOW,
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise RuntimeError(f"Could not read page positions in Word: {exc}") from exc
    if completed.returncode:
        detail = completed.stderr.strip() or completed.stdout.strip() or f"PowerShell exited with code {completed.returncode}"
        raise RuntimeError(f"Could not read page positions in Word: {detail}")
    if completed.stderr.strip():
        log(f"Word pagination warning: {completed.stderr.strip()}")
    try:
        return json.loads(completed.stdout)
    except ValueError as exc:
        raise RuntimeError("Word did not return valid page positions.") from exc


def select_case_tables(doc, docx_path, page_no, log):
    """Select case tables using Word's displayed page number and document order."""
    if page_no < 1:
        raise ValueError("Page must be a positive integer.")
    layout = word_page_layout(docx_path, log)
    all_tables = doc.tables
    try:
        page_numbers = layout["pages"]
        positions = layout["tables"]
        if not isinstance(page_numbers, list) or not isinstance(positions, list):
            raise ValueError("Expected page and table lists")
        if len(positions) != len(all_tables):
            raise ValueError(f"Word found {len(positions)} tables; the document contains {len(all_tables)}")
        if any(type(number) is not int or number < 0 for number in page_numbers):
            raise ValueError("Invalid Word page number")
        for position in positions:
            if (not isinstance(position, dict) or type(position.get("start")) is not int
                    or type(position.get("end")) is not int
                    or not 1 <= position["start"] <= position["end"] <= len(page_numbers)):
                raise ValueError("Invalid Word table position")
    except (KeyError, TypeError, ValueError) as exc:
        raise RuntimeError(f"Could not verify Word page positions: {exc}") from exc

    physical_pages = [index + 1 for index, number in enumerate(page_numbers) if number == page_no]
    if not physical_pages:
        raise RuntimeError(f"Page {page_no} was not found in Word's displayed page numbers.")
    if len(physical_pages) != 1:
        raise RuntimeError(f"Page number {page_no} occurs more than once in Word; its case is ambiguous.")
    physical_page = physical_pages[0]
    candidates = [
        index for index, (table, position) in enumerate(zip(all_tables, positions))
        if case_row(table) is not None and position["start"] <= physical_page <= position["end"]
    ]
    starting = [index for index in candidates if positions[index]["start"] == physical_page]
    matches = starting or candidates
    if not matches:
        raise RuntimeError(f"No case table found on displayed Word page {page_no}.")
    if len(matches) != 1:
        raise RuntimeError(f"More than one case table matches displayed Word page {page_no}; select a different page.")
    first = matches[0]
    selected = [table for table in all_tables[first:] if case_row(table) is not None]
    case_no = selected[0].cell(case_row(selected[0]), 0).text.strip()
    log(f"Word page {page_no} (physical page {physical_page}) -> starting case {case_no}")
    return selected


def increment_case_number(tbl):
    """Return the next case number, incrementing its final component."""
    row = case_row(tbl)
    if row is None:
        raise RuntimeError("Cannot create another case because the last case number is invalid")
    parts = tbl.cell(row, 0).text.strip().split(".")
    parts[-1] = str(int(parts[-1]) + 1).zfill(len(parts[-1]))
    return ".".join(parts)


def set_case_number(tbl, case_no):
    row = case_row(tbl)
    if row is None:
        raise RuntimeError("Cannot update a case because its number is invalid")
    cell = tbl.cell(row, 0)
    old_case_no = cell.text.strip()
    for paragraph in cell.paragraphs:
        replace_in_paragraph(paragraph, old_case_no, case_no)


def append_case_table(doc, template_tbl, case_no):
    """Append a copy of a case table on a new page with the supplied case number."""
    body = doc.element.body
    last_content = body[-2] if len(body) > 1 else None
    has_trailing_page_break = (
        last_content is not None
        and last_content.tag == qn("w:p")
        and any(br.get(W_TYPE) == "page" for br in last_content.iter(W_BR))
    )
    if not has_trailing_page_break:
        page_break = doc.add_paragraph()
        page_break.add_run().add_break(WD_BREAK.PAGE)
    cloned_xml = deepcopy(template_tbl._tbl)
    body.insert(len(body) - 1, cloned_xml)

    from docx.table import Table
    tbl = Table(cloned_xml, doc)
    set_case_number(tbl, case_no)
    return tbl


def ensure_case_tables(doc, tables, required_count, log, stop=None):
    """Number selected cases consecutively and add tables when necessary."""
    if not tables:
        raise RuntimeError("No case tables were selected.")

    template_tbl = tables[0]
    for index in range(1, min(len(tables), required_count)):
        check_stop(stop)
        set_case_number(tables[index], increment_case_number(tables[index - 1]))
    while len(tables) < required_count:
        check_stop(stop)
        case_no = increment_case_number(tables[-1])
        tables.append(append_case_table(doc, template_tbl, case_no))
        log(f"Added case {case_no} on a new page (copied from {template_tbl.cell(case_row(template_tbl), 0).text.strip()})")
    return tables


def set_case_title(tbl, title):
    """Replace only the case title, retaining the first run's formatting."""
    cell = tbl.cell(case_row(tbl), 1)
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.text = ""
    paragraph = cell.paragraphs[0]
    if paragraph.runs:
        paragraph.runs[0].text = title
    else:
        paragraph.add_run(title)


def inject_images(tbl, images, width_cm, log, stop=None, top_gap_cm=0.2):
    """Insert images into the empty 'Hasil Unit Test' row of the given case table."""
    r = case_row(tbl)
    cell = tbl.cell(r + 1, 1)                # empty result row under the case title
    log(f"Injecting into case {tbl.cell(r, 0).text.strip()} ({tbl.cell(r, 1).text.strip()})")
    row = tbl.rows[r + 1]
    properties = row._tr.get_or_add_trPr()
    cant_split = properties.find(qn("w:cantSplit"))
    if cant_split is None:
        cant_split = OxmlElement("w:cantSplit")
        properties.append(cant_split)
    cant_split.set(qn("w:val"), "0")
    if row.height_rule == WD_ROW_HEIGHT_RULE.EXACTLY:
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    first = True
    for img in images:
        check_stop(stop)
        # reuse the existing empty paragraph for the first image, then add new ones
        par = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        with Image.open(img) as screenshot:
            min_width = math.ceil(width_cm / top_gap_cm)
            if screenshot.width < min_width:
                height = max(1, round(screenshot.height * min_width / screenshot.width))
                screenshot = screenshot.resize((min_width, height), Image.Resampling.NEAREST)
            gap_pixels = max(1, round(screenshot.width * top_gap_cm / width_cm))
            padded = Image.new("RGBA", (screenshot.width, screenshot.height + gap_pixels))
            padded.paste(screenshot, (0, gap_pixels))
            image_data = io.BytesIO()
            padded.save(image_data, format="PNG")
        check_stop(stop)
        image_data.seek(0)
        par.add_run().add_picture(image_data, width=Cm(width_cm))
        par.paragraph_format.space_after = Pt(14)   # blank gap between screenshots
        par.paragraph_format.keep_with_next = False
    return tbl


def fill_remark(tbl, remark, reff, log):
    """Replace the expected-result paragraph containing the reference placeholder."""
    if not remark.strip() or re.search(r"\(#?RRN\)", remark, re.IGNORECASE):
        if not reff:
            log("WARNING: retrievalReferenceNumber not found; using RRN NOT FOUND.")
        reff = reff or "RRN NOT FOUND"
        if remark.strip():
            remark = re.sub(r"\(#?RRN\)", lambda _: reff, remark, flags=re.IGNORECASE)
        else:
            remark = f"Transaksi dengan reff: {reff}"
    row = tbl.rows[case_row(tbl) + 2]
    for cell in row.cells:
        for par in cell.paragraphs:
            if re.search(r"\bref{1,2}\s*:\s*x{3,}\b", par.text, re.IGNORECASE):
                replace_in_paragraph(par, par.text, remark)
                log("Updated the case remark.")
                return
    log("WARNING: 'reff: xxx' placeholder not found in the expected-result row.")

# ----------------------------------------------------------------------------
# Main pipeline
# ----------------------------------------------------------------------------
def make_tee(log=print):
    """Show a message AND write it (time stamped) to log.log in the root, which is replaced on every run.
    tee.copy_name is the date_time_ms name used for the copy inside the Project folder."""
    log_file = APP_DIR / "log.log"
    log_file.write_text("", encoding="utf-8")   # start empty: replace the previous run
    copy_name = f"log_{datetime.now():%Y%m%d_%H%M%S_%f}"[:-3] + ".log"

    def tee(msg):
        log(msg)
        with log_file.open("a", encoding="utf-8") as f:
            f.write(f"{datetime.now():%H:%M:%S.%f}"[:-3] + f" {msg}\n")
    tee.log_file = log_file
    tee.copy_name = copy_name
    return tee


def run_pipeline(cfg=None, endpoints=None, log=print, ask_login=None, stop=None):
    """Wrapper: everything that happens (and any error with traceback) goes to the log file.
    cfg=None -> config.json is read here, so a broken config.json is logged too.
    At the end the log is also copied into the Project\\<title> folder."""
    tee = make_tee(log)
    ctx = {}   # filled by _run_pipeline (project_dir)
    try:
        (APP_DIR / "result.txt").write_text("", encoding="utf-8")
        if cfg is None:
            cfg = load_config()
        tee(f"START template='{cfg.get('template')}' title='{cfg.get('title')}' page={cfg.get('page')} "
            f"width={cfg.get('image_width_cm')} height={cfg.get('image_height_cm')} "
            f"manual_login={cfg.get('manual_login')}")
        result = _run_pipeline(cfg, endpoints, tee, ask_login, ctx, stop)
        tee("FINISHED")
        return result
    except StopRequested as exc:
        tee(f"STOPPED: {exc}")
        result_text = "STOPPED: Capture stopped by user; the output document was not replaced.\n"
        (APP_DIR / "result.txt").write_text(result_text, encoding="utf-8")
        if ctx.get("project_dir"):
            (ctx["project_dir"] / "result.txt").write_text(result_text, encoding="utf-8")
        raise
    except Exception as exc:
        tee(f"FAILED: {exc}\n{traceback.format_exc()}")
        raise
    finally:
        if ctx.get("project_dir"):
            shutil.copy2(tee.log_file, ctx["project_dir"] / tee.copy_name)


def _run_pipeline(cfg, endpoints, log, ask_login, ctx, stop=None):
    """Endpoint i goes to the i-th case after cfg['page'], with its own screenshot sub-folder and reff."""
    check_stop(stop)
    endpoints = endpoints if endpoints is not None else load_endpoints()
    case_titles = load_case_titles()
    remarks = load_remarks()
    log(f"Endpoints: {endpoints}")
    if not endpoints:
        raise ValueError("Endpoints is empty, please put at least one endpoint (URL or .html file), one per line")
    template_name = cfg["template"].strip()
    title = cfg["title"].strip()
    if not template_name or not title:
        raise ValueError("Template and Title can't be empty.")
    template = APP_DIR / template_name      # relative name = same directory as config.json
    if template.suffix.lower() != ".docx":
        template_name += ".docx"            # extension is optional in config
        template = APP_DIR / template_name
    if not template.exists():
        raise FileNotFoundError(f'File "{template_name}" not found')
    cfg = {**cfg, "_custom_css_content": load_custom_css(cfg)}
    image_width = image_dimension(cfg["image_width_cm"], "Width Image")
    image_height = image_dimension(cfg.get("image_height_cm", DEFAULT_CONFIG["image_height_cm"]), "Height Image")
    top_gap = min(0.2, image_height * 0.1)
    rounding_margin = min(0.03, image_height * 0.01)
    max_aspect_ratio = (image_height - top_gap - rounding_margin) / image_width
    if not math.isfinite(max_aspect_ratio) or max_aspect_ratio <= 0:
        raise ValueError("Width Image and Height Image produce an invalid image aspect ratio.")

    out_name = output_filename(title)
    # Project\<title>\ holds every output (created when missing, reused when it exists)
    project_dir = APP_DIR / "Project" / safe_name(title)
    project_dir.mkdir(parents=True, exist_ok=True)
    ctx["project_dir"] = project_dir
    log(f"Project folder: {project_dir}")
    if ENDPOINTS_FILE.exists():
        shutil.copy2(ENDPOINTS_FILE, project_dir / ENDPOINTS_FILE.name)   # keep the endpoints used for this run
    if CASES_FILE.exists():
        shutil.copy2(CASES_FILE, project_dir / CASES_FILE.name)
    if REMARKS_FILE.exists():
        shutil.copy2(REMARKS_FILE, project_dir / REMARKS_FILE.name)
    out_docx = project_dir / out_name
    shots_root = project_dir / "Screenshots"                # parent of per-endpoint folders

    with tempfile.TemporaryDirectory(prefix="auto-web-capture-") as directory:
        template_copy = Path(directory) / template.name
        shutil.copyfile(template, template_copy)
        doc = Document(str(template_copy))
        check_stop(stop)
        tables = select_case_tables(doc, template_copy, int(cfg["page"]), log)
    check_stop(stop)
    apply_title(doc, title, out_name)
    if cfg.get("update_toc", False):
        enable_field_updates_on_open(doc)
    ensure_case_tables(doc, tables, len(endpoints), log, stop)
    for i in range(len(endpoints)):
        check_stop(stop)
        set_case_title(tables[i], case_titles[i] if i < len(case_titles) else "")
    results = []   # one line per endpoint for result.txt
    for i, source in enumerate(endpoints):
        n = i + 1
        try:
            check_stop(stop)
            tbl = tables[i]      # next endpoint -> next case
            r = case_row(tbl)
            case_no, case_title = tbl.cell(r, 0).text.strip(), tbl.cell(r, 1).text.strip()
            log(f"=== Endpoint {n}/{len(endpoints)}: {source} -> case {case_no}")
            shots_dir = shots_root / safe_name(f"{case_no} {case_title}")   # one folder per endpoint
            capture_cfg = {**cfg, "_max_image_aspect_ratio": max_aspect_ratio, "_stop": stop}
            images, data = take_screenshots(capture_cfg, source, shots_dir, log, ask_login)
            check_stop(stop)
            inject_images(tbl, images, image_width, log, stop, top_gap)
            check_stop(stop)
            reff = data.get("reff")
            fill_remark(tbl, remarks[i] if i < len(remarks) else "", reff, log)
            results.append(f"Endpoint {n}: OK - case {case_no}, {len(images)} screenshots, reff {reff or '-'}")
        except StopRequested:
            raise
        except Exception as exc:   # one bad endpoint must not stop the others
            log(f"Endpoint {n} ERROR: {exc}\n{traceback.format_exc()}")
            results.append(f"Endpoint {n}: ERROR - {exc}")
    check_stop(stop)
    # result.txt: simple per-endpoint status, next to the Word file
    result_file = project_dir / "result.txt"
    result_text = "\n".join(results) + "\n"
    result_file.write_text(result_text, encoding="utf-8")
    (APP_DIR / "result.txt").write_text(result_text, encoding="utf-8")
    if any(" ERROR - " in line for line in results):
        try:
            os.startfile(result_file)   # open result.txt automatically when something failed
        except OSError as exc:
            log(f"Could not open result.txt: {exc}")
    if not any(" OK - " in line for line in results):
        raise RuntimeError("All endpoints failed, see result.txt")
    with tempfile.NamedTemporaryFile(prefix=".capture-", suffix=".docx", dir=project_dir, delete=False) as file:
        temporary_docx = Path(file.name)
    try:
        check_stop(stop)
        doc.save(str(temporary_docx))
        check_stop(stop)
        if cfg.get("update_toc", False):
            update_toc_page_numbers(temporary_docx, log)
        else:
            log("TOC update skipped.")
        check_stop(stop)
        if stop is None:
            os.replace(temporary_docx, out_docx)
        else:
            stop.publish(temporary_docx, out_docx)
    except PermissionError as exc:
        raise PermissionError(f"Cannot write {out_docx.name}: close it in Word and run again") from exc
    finally:
        temporary_docx.unlink(missing_ok=True)
    log(f"DONE\n  Word  : {out_docx}\n  Shots : {shots_root}\n  Result: {result_file}")
    return out_docx, shots_root


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------
def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, font, messagebox

    root = tk.Tk()
    root.withdraw()
    try:
        cfg = load_config()
    except Exception as exc:   # broken config.json: log it and tell the user
        log_startup(f"FAILED: {exc}\n{traceback.format_exc()}")
        make_tee()(f"FAILED: {exc}\n{traceback.format_exc()}")
        messagebox.showerror("Error", str(exc), parent=root)
        root.destroy()
        return
    root.title(f"Auto Web Capture v{APP_VERSION}")
    root.iconbitmap(str(Path(__file__).resolve().with_name("app.ico")))
    width, height = 800, 460
    x = max((root.winfo_screenwidth() - width) // 2, 0)
    y = max((root.winfo_screenheight() - height) // 2, 0)
    root.geometry(f"{width}x{height}+{x}+{y}")
    root.deiconify()

    canvas = tk.Canvas(root, highlightthickness=0)
    scrollbar = ttk.Scrollbar(root, orient="vertical", command=canvas.yview)
    scrollbar.pack(side="right", fill="y")
    canvas.configure(yscrollcommand=scrollbar.set)
    canvas.pack(side="left", fill="both", expand=True)
    content = ttk.Frame(canvas)
    content_window = canvas.create_window((0, 0), window=content, anchor="nw")
    content.bind("<Configure>", lambda event: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Configure>", lambda event: canvas.itemconfigure(content_window, width=event.width))

    def scroll_form(event):
        if event.widget.winfo_class() not in ("Text", "Scrollbar", "TScrollbar") and event.delta:
            steps = int(event.delta / 120) or (1 if event.delta > 0 else -1)
            canvas.yview_scroll(-steps, "units")
            return "break"

    root.bind_all("<MouseWheel>", scroll_form)

    # ---- settings fields -------------------------------------------------
    form = ttk.Frame(content, padding=8)
    form.pack(fill="x")
    vars_ = {
        "template": tk.StringVar(value=cfg["template"]),
        "title": tk.StringVar(value=cfg["title"]),
        "page": tk.StringVar(value=str(cfg["page"])),
        "image_width_cm": tk.StringVar(value=str(cfg["image_width_cm"])),
        "image_height_cm": tk.StringVar(value=str(cfg["image_height_cm"])),
        "manual_login": tk.BooleanVar(value=cfg["manual_login"]),
        "custom_css_path": tk.StringVar(value=cfg["custom_css_path"]),
        "update_toc": tk.BooleanVar(value=cfg["update_toc"]),
        "use_custom_css": tk.BooleanVar(value=cfg["use_custom_css"]),
        "show_details": tk.BooleanVar(value=cfg["show_details"]),
        "disable_website_css": tk.BooleanVar(value=cfg["disable_website_css"]),
        "disable_magic_css_on_html": tk.BooleanVar(value=cfg["disable_magic_css_on_html"]),
    }
    rows = [("Word template / Source", "template", True),
            ("Word title", "title", False), ("Word page number (1st endpoint)", "page", False),
            ("Width Image (cm)", "image_width_cm", False),
            ("Height Image (cm)", "image_height_cm", False)]
    for r, (label, key, browse) in enumerate(rows):
        ttk.Label(form, text=label).grid(row=r, column=0, sticky="w", pady=2)
        entry = ttk.Entry(form, textvariable=vars_[key], width=80)
        entry.grid(row=r, column=1, sticky="we", padx=4)
        if key in ("image_width_cm", "image_height_cm"):
            entry.bind("<FocusOut>", lambda event, k=key, name=label: persist_dimension(k, name))
        if browse:
            ttk.Button(form, text="Browse", command=lambda k=key: vars_[k].set(
                filedialog.askopenfilename(parent=root, filetypes=[("Word documents", "*.docx")])
                or vars_[k].get())).grid(row=r, column=2)
    def persist_preferences():
        cfg.update({key: vars_[key].get() for key in
                    ("custom_css_path", "update_toc", "use_custom_css", "show_details",
                     "disable_website_css", "disable_magic_css_on_html")})
        try:
            save_config(cfg)
        except OSError as exc:
            messagebox.showerror("Error", f"Could not save settings: {exc}", parent=root)

    def persist_dimension(key, label):
        try:
            value = image_dimension(vars_[key].get(), label)
            save_config({**cfg, key: value})
        except (ValueError, OSError) as exc:
            messagebox.showerror("Error", str(exc), parent=root)
        else:
            cfg[key] = value

    def browse_css():
        path = filedialog.askopenfilename(parent=root, filetypes=[("CSS files", "*.css")])
        if path:
            vars_["custom_css_path"].set(path)
            persist_preferences()

    css_row = len(rows)
    ttk.Label(form, text="Custom CSS").grid(row=css_row, column=0, sticky="w", pady=2)
    css_entry = ttk.Entry(form, textvariable=vars_["custom_css_path"], width=80)
    css_entry.grid(row=css_row, column=1, sticky="we", padx=4)
    css_entry.bind("<FocusOut>", lambda event: persist_preferences())
    css_browse = ttk.Button(form, text="Browse", command=browse_css)
    css_browse.grid(row=css_row, column=2)

    def update_css_controls():
        state = ["!disabled"] if vars_["use_custom_css"].get() else ["disabled"]
        css_entry.state(state)
        css_browse.state(state)

    def on_css_toggle():
        update_css_controls()
        persist_preferences()

    update_css_controls()
    # endpoints: one per line, in order (1st -> start page, 2nd -> next page, ...)
    ttk.Label(form, text="Endpoints (one per line)").grid(row=css_row + 1, column=0, sticky="nw", pady=2)
    ep_box = tk.Text(form, height=4, width=80)
    ep_box.grid(row=css_row + 1, column=1, sticky="we", padx=4)
    ep_box.insert("1.0", "\n".join(load_endpoints()))
    ttk.Label(form, text="Case titles (one per endpoint)").grid(row=css_row + 2, column=0, sticky="nw", pady=2)
    case_box = tk.Text(form, height=4, width=80)
    case_box.grid(row=css_row + 2, column=1, sticky="we", padx=4)
    case_box.insert("1.0", "\n".join(load_case_titles()))
    ttk.Label(form, text="Remarks (one per endpoint)").grid(row=css_row + 3, column=0, sticky="nw", pady=2)
    remarks_box = tk.Text(form, height=4, width=80)
    remarks_box.grid(row=css_row + 3, column=1, sticky="we", padx=4)
    remarks_text = "\n".join(load_remarks())
    remarks_box.insert("1.0", remarks_text)
    remarks_box.tag_configure("placeholder", foreground="gray")
    placeholder_visible = False

    def show_remarks_placeholder(event=None):
        nonlocal placeholder_visible
        if not remarks_box.get("1.0", "end-1c"):
            remarks_box.insert("1.0", "Transaksi dengan reff: (#RRN)", "placeholder")
            placeholder_visible = True

    def hide_remarks_placeholder(event=None):
        nonlocal placeholder_visible
        if placeholder_visible:
            remarks_box.delete("1.0", "end")
            placeholder_visible = False

    remarks_box.bind("<FocusIn>", hide_remarks_placeholder)
    remarks_box.bind("<FocusOut>", show_remarks_placeholder)
    if not remarks_text:
        show_remarks_placeholder()
    # note_font = font.nametofont("TkDefaultFont", root=root).copy()
    note_font = font.nametofont("TkDefaultFont").copy()
    note_font.configure(slant="italic")
    ttk.Label(form, text="Note: use (RRN) or (#RRN) to extract retrievalReferenceNumber from image",
              font=note_font, foreground="#666666").grid(
        row=css_row + 4, column=1, sticky="w", padx=4, pady=(0, 8))
    options = ttk.Frame(form)
    options.grid(row=css_row + 5, column=1, sticky="w", padx=4)
    ttk.Checkbutton(options, text="Update table of contents",
                    variable=vars_["update_toc"], command=persist_preferences).grid(row=0, column=0, sticky="w")
    ttk.Checkbutton(options, text="Use custom CSS",
                    variable=vars_["use_custom_css"], command=on_css_toggle).grid(row=0, column=1, sticky="w", padx=(16, 0))
    ttk.Checkbutton(options, text="Disable website CSS",
                    variable=vars_["disable_website_css"], command=persist_preferences).grid(row=1, column=0, sticky="w")
    ttk.Checkbutton(options, text="Disable Magic CSS from HTML",
                    variable=vars_["disable_magic_css_on_html"], command=persist_preferences).grid(
        row=1, column=1, sticky="w", padx=(16, 0))
    form.columnconfigure(1, weight=1)

    # ---- log + run -------------------------------------------------------
    logbox = tk.Text(content, height=6)
    if vars_["show_details"].get():
        logbox.pack(fill="both", expand=True, padx=8, pady=4)

    actions = ttk.Frame(content)
    actions.pack(pady=4)

    def toggle_details():
        visible = not vars_["show_details"].get()
        vars_["show_details"].set(visible)
        if visible:
            logbox.pack(fill="both", expand=True, padx=8, pady=4, before=actions)
        else:
            logbox.pack_forget()
        details_btn.config(text="Hide details" if visible else "Show details")
        persist_preferences()

    details_btn = ttk.Button(actions, text="Hide details" if vars_["show_details"].get() else "Show details",
                             command=toggle_details)
    details_btn.pack(side="left", padx=4)

    def clear_cache():
        nonlocal placeholder_visible
        if not messagebox.askyesno(
            "Clear cache", "Reset all settings and clear the endpoint, case and remark lists? "
            "Application libraries and startup cache will be kept.", parent=root
        ):
            return
        try:
            clear_app_settings()
        except OSError as exc:
            messagebox.showerror("Error", f"Could not clear app settings: {exc}", parent=root)
            return
        cfg.clear()
        cfg.update(deepcopy(DEFAULT_CONFIG))
        for key, var in vars_.items():
            var.set(cfg[key])
        update_css_controls()
        ep_box.delete("1.0", "end")
        case_box.delete("1.0", "end")
        remarks_box.delete("1.0", "end")
        placeholder_visible = False
        show_remarks_placeholder()
        logbox.delete("1.0", "end")
        logbox.pack_forget()
        details_btn.config(text="Show details")
        messagebox.showinfo("Clear cache", "Settings, endpoints, cases and remarks have been cleared.", parent=root)

    clear_btn = ttk.Button(actions, text="Clear cache", command=clear_cache)
    clear_btn.pack(side="left", padx=4)

    def log(msg):
        # called from worker thread -> schedule on the UI thread
        root.after(0, lambda: (logbox.insert("end", msg + "\n"), logbox.see("end")))

    def ask_login():
        """Block the worker thread until the user confirms login in the browser."""
        ev = threading.Event()
        root.after(0, lambda: (messagebox.showinfo(
            "Login", "Log in / open the log page in the browser, then click OK."), ev.set()))
        ev.wait()

    def collect():
        """Read the form into a config dict and persist it."""
        c = {**cfg, **{k: v.get() for k, v in vars_.items()}}   # keep keys that are not in the form (skip_sources)
        try:
            c["page"] = int(c["page"])
        except ValueError as exc:
            raise ValueError("Page must be an integer.") from exc
        c["image_width_cm"] = image_dimension(c["image_width_cm"], "Width Image")
        c["image_height_cm"] = image_dimension(c["image_height_cm"], "Height Image")
        save_config(c)
        cfg.update(c)
        eps = [l.strip() for l in ep_box.get("1.0", "end").splitlines() if l.strip()]
        save_endpoints(eps)
        titles_text = case_box.get("1.0", "end-1c")
        save_case_titles([line.strip() for line in titles_text.split("\n")] if titles_text else [])
        remarks_text = "" if placeholder_visible else remarks_box.get("1.0", "end-1c")
        save_remarks(remarks_text.split("\n") if remarks_text else [])
        return c, eps

    stop = None
    capture_running = False

    def on_run():
        nonlocal stop, capture_running
        try:
            c, eps = collect()
        except (ValueError, OSError) as exc:
            message = str(exc)
            make_tee(log)(f"FAILED: {message}")
            messagebox.showerror("Error", message)
            return
        btn.config(state="disabled")
        clear_btn.config(state="disabled")
        stop = StopController()
        capture_running = True
        stop_btn.config(state="normal")
        status.set("Capturing and injecting into Word...")
        loading.pack(side="left", padx=4)
        animate_loading()

        def work():
            try:
                run_pipeline(c, eps, log, ask_login, stop)
            except StopRequested:
                root.after(0, lambda: (
                    finish_capture(), messagebox.showinfo("Stopped", "Capture stopped safely. "
                                                        "The output document was not replaced.")))
            except Exception as exc:
                log(f"ERROR: {exc}")
                root.after(0, lambda message=str(exc): (
                    finish_capture(), messagebox.showerror("Error", message)))
            else:
                root.after(0, lambda: (
                    finish_capture(), messagebox.showinfo("Done", "Word file and screenshots created.")))
        threading.Thread(target=work, daemon=True).start()

    def on_stop():
        if not capture_running:
            return
        if not messagebox.askyesno(
            "Stop capture", "The file can be corrupt if the process is interrupted. "
            "Are you sure you want to stop?", parent=root
        ):
            return
        if capture_running and stop is not None:
            if stop.request():
                stop_btn.config(state="disabled")
                status.set("Stopping safely, please wait...")
            else:
                messagebox.showinfo("Stop capture", "The document has already been saved.", parent=root)

    def open_project_folder():
        title = vars_["title"].get().strip()
        if not title:
            messagebox.showinfo("Open project folder", "Enter a Word title first.", parent=root)
            return
        project_dir = APP_DIR / "Project" / safe_name(title)
        try:
            if not project_dir.is_dir():
                messagebox.showinfo("Open project folder", f"Project folder not found:\n{project_dir}", parent=root)
                return
            os.startfile(str(project_dir))
        except OSError as exc:
            messagebox.showerror("Open project folder", f"Could not open project folder: {exc}", parent=root)

    capture_area = ttk.Frame(content)
    capture_area.pack(pady=6)
    btn = ttk.Button(capture_area, text="Capture & Inject into Word", command=on_run, state="disabled")
    btn.pack(side="left")
    stop_btn = ttk.Button(capture_area, text="Stop", command=on_stop, state="disabled")
    stop_btn.pack(side="left", padx=4)
    ttk.Button(capture_area, text="Open project folder", command=open_project_folder).pack(side="left", padx=4)
    loading = ttk.Label(capture_area, width=2)
    loading_job = None

    status = tk.StringVar(value="Checking Microsoft Word and browser...")
    ttk.Label(content, textvariable=status).pack()

    def animate_loading(index=0):
        nonlocal loading_job
        loading.config(text="|/-\\"[index % 4])
        loading_job = root.after(150, lambda: animate_loading(index + 1))

    def finish_capture():
        nonlocal loading_job, capture_running, stop
        if loading_job is not None:
            root.after_cancel(loading_job)
            loading_job = None
        loading.pack_forget()
        status.set("Ready")
        capture_running = False
        stop = None
        btn.config(state="normal")
        clear_btn.config(state="normal")
        stop_btn.config(state="disabled")

    startup_result = Queue()

    def check_dependencies():
        for title, check in (("Microsoft Word", check_word_available), ("Browser", check_browser_available)):
            try:
                check()
            except Exception as exc:
                startup_result.put((title, str(exc), traceback.format_exc()))
                return
        startup_result.put(None)

    def finish_startup():
        try:
            result = startup_result.get_nowait()
        except Empty:
            root.after(100, finish_startup)
            return
        if result is None:
            try:
                log_startup("READY: Microsoft Word and browser checks passed")
            except OSError as exc:
                messagebox.showerror("Error", f"Could not write startup.log: {exc}", parent=root)
                root.destroy()
                return
            status.set("Ready")
            btn.config(state="normal")
            return
        title, message, details = result
        try:
            log_startup(f"FAILED: {message}\n{details}")
        except OSError as log_exc:
            message += f"\n\nCould not write startup.log: {log_exc}"
        try:
            make_tee()(f"FAILED: {message}\n{details}")
        except OSError as log_exc:
            message += f"\n\nCould not write log.log: {log_exc}"
        messagebox.showerror(title, message, parent=root)
        root.destroy()

    threading.Thread(target=check_dependencies, daemon=True).start()
    root.after(100, finish_startup)
    def close_window():
        if capture_running:
            messagebox.showinfo("Capture in progress", "Stop the capture and wait for it to finish before closing.",
                                parent=root)
            return
        persist_preferences()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", close_window)
    root.mainloop()


if __name__ == "__main__":
    try:
        ensure_standard_handles()
        if "--cli" in sys.argv:
            try:
                ensure_cli_input_files()
                try:
                    check_word_available()
                    check_browser_available()
                except RuntimeError as exc:
                    make_tee()(f"FAILED: {exc}")
                    raise
                log_startup("READY: Microsoft Word and browser checks passed")
            except Exception as exc:
                log_startup(f"FAILED: {exc}\n{traceback.format_exc()}")
                sys.exit(f"ERROR: {exc}")
            try:
                run_pipeline(ask_login=lambda: input("Log in in the browser, then press Enter here... "))
            except Exception as exc:   # already written to the log file by run_pipeline
                sys.exit(f"ERROR: {exc}")   # friendly message instead of a traceback
        else:
            run_gui()
    except Exception as exc:
        report_startup_failure(exc)
        raise
