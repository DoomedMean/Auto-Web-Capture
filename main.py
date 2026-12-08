"""
Auto Web Capture
================
1. Opens a log page (live URL or a saved .html file) in a browser (Playwright).
2. Takes screenshots of regions "from field A to field B" of a given log entry (by ID).
3. Saves every screenshot into ONE folder (next to the Word template).
4. Injects the screenshots into the Word template at the chosen page and
   saves the result as "Hasil UT <Title>.docx" in the SAME folder as the template.

Run:  python main.py          (GUI)
      python main.py --cli    (no GUI, uses config.json)

Files:
    main.py      - browser capture, Word injection, GUI/CLI (this file)
    config.json  - settings (template, title, page, ...); template file sits next to it
    endpoints.txt - one endpoint per line; endpoint N -> case N after the start page
    cases.txt      - one case title per line, in endpoint order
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
import json
import os
import re
import shutil
import sys
import subprocess
import threading
import traceback
from copy import deepcopy
from datetime import datetime
from pathlib import Path
from queue import Empty, Queue

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Cm, Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import handlers
COMPILED = "__compiled__" in globals()
APP_DIR = Path(sys.argv[0] if COMPILED else __file__).resolve().parent
DATA_DIR = Path(os.environ["LOCALAPPDATA"]) / "AutoWebCapture" if COMPILED else APP_DIR
CONFIG_FILE = DATA_DIR / "config.json"
ENDPOINTS_FILE = DATA_DIR / "endpoints.txt"
CASES_FILE = DATA_DIR / "cases.txt"
DEFAULT_CONFIG = {
    "template": "", "title": "", "page": 4, "image_width_cm": 13.0,
    "manual_login": False, "skip_sources": ["FDS"],
}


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
    """Launch Edge or Chrome and report why neither browser could be started."""
    from playwright.sync_api import Error as PlaywrightError

    errors = []
    for channel, name in (("msedge", "Microsoft Edge"), ("chrome", "Google Chrome")):
        try:
            return playwright.chromium.launch(channel=channel, headless=headless)
        except PlaywrightError as exc:
            detail = str(exc).splitlines()
            errors.append(f"{name}: {detail[0] if detail else 'Browser launch failed'}")
    raise RuntimeError(
        "Microsoft Edge or Google Chrome is not installed or could not be started. "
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
        return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"{CONFIG_FILE.name} is not valid JSON: {exc.msg} (line {exc.lineno}, column {exc.colno})")


def save_config(cfg):
    CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
    CONFIG_FILE.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")


def ensure_cli_input_files():
    """Create missing CLI input files without modifying existing ones."""
    for path in (ENDPOINTS_FILE, CASES_FILE):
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
    ENDPOINTS_FILE.write_text("\n".join(endpoints) + "\n", encoding="utf-8")


def load_case_titles():
    """Read case titles, retaining blank lines to keep endpoint positions aligned."""
    if not CASES_FILE.exists():
        return []
    return [line.strip() for line in CASES_FILE.read_text(encoding="utf-8").splitlines()]


def save_case_titles(titles):
    CASES_FILE.parent.mkdir(parents=True, exist_ok=True)
    CASES_FILE.write_text("\n".join(titles) + ("\n" if titles else ""), encoding="utf-8")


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
([id, start, end, fromLine]) => {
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
    // optional: start at the code line that begins with `fromLine` (ex. "SOAP") inside the start value
    if (fromLine) {
        const lines = [...(dtStart.nextElementSibling || dtStart).querySelectorAll('.line')];
        const line = lines.find(l => txt(l).replace(/\\s+/g, ' ').replace(/^\\d+\\s*/, '').startsWith(fromLine));
        if (!line) return {error: 'Line starting with "' + fromLine + '" not found in ID ' + id};
        top = line.getBoundingClientRect().top;
    }
    const r1 = ddEnd.getBoundingClientRect();
    const re = entry.getBoundingClientRect();
    const sx = window.scrollX, sy = window.scrollY;
    return {
        x: re.left + sx, y: top + sy,
        width: re.width, height: (r1.bottom - top),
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


def take_screenshots(cfg, source, out_dir, log, ask_login=None):
    """Capture every log entry of one endpoint (source) into out_dir. Returns PNG paths in order."""
    from playwright.sync_api import sync_playwright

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

    with sync_playwright() as pw:
        browser = launch_installed_browser(pw, headless=not cfg["manual_login"])

        # device_scale_factor=2 -> sharper screenshots
        context = browser.new_context(viewport={"width": 1600, "height": 1000}, device_scale_factor=2)
        page = context.new_page()
        log(f"Opening {url}")
        try:
            page.goto(url, wait_until="load")
        except Exception as exc:
            raise RuntimeError(f"cannot be reached ({str(exc).splitlines()[0]})")
        # the page has <meta refresh> that sends you to the login page; disable it
        page.evaluate("document.querySelectorAll('meta[http-equiv=refresh]').forEach(m => m.remove())")

        if cfg["manual_login"] and ask_login:
            ask_login()  # user logs in / navigates, then confirms
            page.evaluate("document.querySelectorAll('meta[http-equiv=refresh]').forEach(m => m.remove())")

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
            handler = handlers.pick_handler(e)            # incoming / outgoing / by type / other
            log(f"ID {e['id']} type '{e['type']}' -> handler {handler.NAME}")
            if hasattr(handler, "extract"):               # optional: handler pulls values for Word
                data.update(handler.extract(e))
            for region in handler.build_regions(e):
                suffix, start, end = region[:3]
                from_line = region[3] if len(region) > 3 else None   # optional 4th item: start at this code line
                region = page.evaluate(JS_FIND_REGION, [e["id"], start, end, from_line])
                if "error" in region:
                    raise RuntimeError(f"ID {e['id']} ({handler.NAME}): {region['error']}")
                shot_no += 1
                target = out_dir / (safe_name(f"{shot_no:02d}_{e['id']}_{handler.NAME}_{suffix}") + ".png")
                # small padding so borders are not cut (no top padding when starting at a code line)
                pad_top = 0 if from_line else 4
                clip = {
                    "x": max(region["x"] - 4, 0), "y": max(region["y"] - pad_top, 0),
                    "width": region["width"] + 8, "height": region["height"] + pad_top + 4,
                }
                page.screenshot(path=str(target), clip=clip, full_page=True)
                log(f"  saved {target.name}")
                paths.append(target)
        browser.close()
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


def find_tables_by_page(doc):
    """
    Map page number -> list of case tables on that page.
    Page = 1 + number of hard page breaks before the table (the template puts
    a page break before every case table, so this matches Word's pages).
    """
    pages = {}
    page = 1
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            page += sum(1 for br in el.iter(W_BR) if br.get(W_TYPE) == "page")
        elif el.tag == qn("w:tbl"):
            from docx.table import Table
            tbl = Table(el, doc)
            if case_row(tbl) is not None:
                pages.setdefault(page, []).append(tbl)
    return pages


def get_case_table(doc, page_no, offset=0):
    """Return the case table `offset` cases after the one on page_no (raises a clear error if none)."""
    pages = find_tables_by_page(doc)
    if page_no not in pages:
        raise RuntimeError(f"No case table found on page {page_no}. Pages with cases: {sorted(pages)}")
    ordered = [t for p in sorted(pages) if p >= page_no for t in pages[p]]
    if offset >= len(ordered):
        raise RuntimeError(f"Not enough cases after page {page_no} for endpoint #{offset + 1}")
    return ordered[offset]


def increment_case_number(tbl):
    """Return the next case number, incrementing its final component."""
    row = case_row(tbl)
    if row is None:
        raise RuntimeError("Cannot create another case because the last case number is invalid")
    parts = tbl.cell(row, 0).text.strip().split(".")
    parts[-1] = str(int(parts[-1]) + 1).zfill(len(parts[-1]))
    return ".".join(parts)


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
    row = case_row(tbl)
    old_case_no = tbl.cell(row, 0).text.strip()
    for paragraph in tbl.cell(row, 0).paragraphs:
        replace_in_paragraph(paragraph, old_case_no, case_no)
    return tbl


def ensure_case_tables(doc, page_no, required_count, log):
    """Add matching case tables on new pages until every endpoint has a case."""
    pages = find_tables_by_page(doc)
    tables = [tbl for page in sorted(pages) if page >= page_no for tbl in pages[page]]
    if not tables:
        raise RuntimeError(f"No case table found on page {page_no}. Pages with cases: {sorted(pages)}")

    template_tbl = tables[0]
    while len(tables) < required_count:
        case_no = increment_case_number(tables[-1])
        tables.append(append_case_table(doc, template_tbl, case_no))
        log(f"Added case {case_no} on a new page (copied from {template_tbl.cell(case_row(template_tbl), 0).text.strip()})")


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


def inject_images(tbl, images, width_cm, log):
    """Insert images into the empty 'Hasil Unit Test' row of the given case table."""
    r = case_row(tbl)
    cell = tbl.cell(r + 1, 1)                # empty result row under the case title
    log(f"Injecting into case {tbl.cell(r, 0).text.strip()} ({tbl.cell(r, 1).text.strip()})")
    first = True
    for img in images:
        # reuse the existing empty paragraph for the first image, then add new ones
        par = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        par.add_run().add_picture(str(img), width=Cm(width_cm))
        par.paragraph_format.space_after = Pt(14)   # blank gap between screenshots
    return tbl


def fill_reff(tbl, reff, log):
    """Replace the 'xxxxxxxx' placeholder after 'reff:' in the expected-result row."""
    for row in tbl.rows:
        for cell in row.cells:
            for par in cell.paragraphs:
                m = re.search(r"reff:\s*(x{3,})", par.text)
                if m:
                    replace_in_paragraph(par, m.group(1), reff)
                    log(f"Replaced reff placeholder with {reff}")
                    return
    log("WARNING: 'reff: xxxxxxxx' placeholder not found in the case table")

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


def run_pipeline(cfg=None, endpoints=None, log=print, ask_login=None):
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
            f"width={cfg.get('image_width_cm')} manual_login={cfg.get('manual_login')}")
        result = _run_pipeline(cfg, endpoints, tee, ask_login, ctx)
        tee("FINISHED")
        return result
    except Exception as exc:
        tee(f"FAILED: {exc}\n{traceback.format_exc()}")
        raise
    finally:
        if ctx.get("project_dir"):
            shutil.copy2(tee.log_file, ctx["project_dir"] / tee.copy_name)


def _run_pipeline(cfg, endpoints, log, ask_login, ctx):
    """Endpoint i goes to the i-th case after cfg['page'], with its own screenshot sub-folder and reff."""
    endpoints = endpoints if endpoints is not None else load_endpoints()
    case_titles = load_case_titles()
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
    out_docx = project_dir / out_name
    shots_root = project_dir / "Screenshots"                # parent of per-endpoint folders

    doc = Document(str(template))
    apply_title(doc, title, out_name)
    enable_field_updates_on_open(doc)
    ensure_case_tables(doc, int(cfg["page"]), len(endpoints), log)
    for i in range(len(endpoints)):
        set_case_title(get_case_table(doc, int(cfg["page"]), i),
                       case_titles[i] if i < len(case_titles) else "")
    results = []   # one line per endpoint for result.txt
    for i, source in enumerate(endpoints):
        n = i + 1
        try:
            tbl = get_case_table(doc, int(cfg["page"]), i)      # next endpoint -> next case
            r = case_row(tbl)
            case_no, case_title = tbl.cell(r, 0).text.strip(), tbl.cell(r, 1).text.strip()
            log(f"=== Endpoint {n}/{len(endpoints)}: {source} -> case {case_no}")
            shots_dir = shots_root / safe_name(f"{case_no} {case_title}")   # one folder per endpoint
            images, data = take_screenshots(cfg, source, shots_dir, log, ask_login)
            inject_images(tbl, images, float(cfg["image_width_cm"]), log)
            reff = data.get("reff")
            if reff:
                fill_reff(tbl, reff, log)
            results.append(f"Endpoint {n}: OK - case {case_no}, {len(images)} screenshots, reff {reff or '-'}")
        except Exception as exc:   # one bad endpoint must not stop the others
            log(f"Endpoint {n} ERROR: {exc}\n{traceback.format_exc()}")
            results.append(f"Endpoint {n}: ERROR - {exc}")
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
    try:
        doc.save(str(out_docx))
    except PermissionError:
        raise PermissionError(f"Cannot write {out_docx.name}: close it in Word and run again")
    update_toc_page_numbers(out_docx, log)
    log(f"DONE\n  Word  : {out_docx}\n  Shots : {shots_root}\n  Result: {result_file}")
    return out_docx, shots_root


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------
def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    root = tk.Tk()
    root.withdraw()
    try:
        cfg = load_config()
    except Exception as exc:   # broken config.json: log it and tell the user
        make_tee()(f"FAILED: {exc}\n{traceback.format_exc()}")
        messagebox.showerror("Error", str(exc), parent=root)
        root.destroy()
        return
    root.title("Auto Web Capture")
    width, height = 800, 600
    x = max((root.winfo_screenwidth() - width) // 2, 0)
    y = max((root.winfo_screenheight() - height) // 2, 0)
    root.geometry(f"{width}x{height}+{x}+{y}")
    root.deiconify()

    # ---- settings fields -------------------------------------------------
    form = ttk.Frame(root, padding=8)
    form.pack(fill="x")
    vars_ = {
        "template": tk.StringVar(value=cfg["template"]),
        "title": tk.StringVar(value=cfg["title"]),
        "page": tk.StringVar(value=str(cfg["page"])),
        "image_width_cm": tk.StringVar(value=str(cfg["image_width_cm"])),
        "manual_login": tk.BooleanVar(value=cfg["manual_login"]),
    }
    rows = [("Word template", "template", True),
            ("Word title", "title", False), ("Inject on page (1st endpoint)", "page", False),
            ("Image width (cm)", "image_width_cm", False)]
    for r, (label, key, browse) in enumerate(rows):
        ttk.Label(form, text=label).grid(row=r, column=0, sticky="w", pady=2)
        ttk.Entry(form, textvariable=vars_[key], width=80).grid(row=r, column=1, sticky="we", padx=4)
        if browse:
            ttk.Button(form, text="Browse", command=lambda k=key: vars_[k].set(
                filedialog.askopenfilename(parent=root, filetypes=[("Word documents", "*.docx")])
                or vars_[k].get())).grid(row=r, column=2)
    # endpoints: one per line, in order (1st -> start page, 2nd -> next page, ...)
    ttk.Label(form, text="Endpoints (one per line)").grid(row=len(rows), column=0, sticky="nw", pady=2)
    ep_box = tk.Text(form, height=4, width=80)
    ep_box.grid(row=len(rows), column=1, sticky="we", padx=4)
    ep_box.insert("1.0", "\n".join(load_endpoints()))
    ttk.Label(form, text="Case titles (one per endpoint)").grid(row=len(rows) + 1, column=0, sticky="nw", pady=2)
    case_box = tk.Text(form, height=4, width=80)
    case_box.grid(row=len(rows) + 1, column=1, sticky="we", padx=4)
    case_box.insert("1.0", "\n".join(load_case_titles()))
    ttk.Checkbutton(form, text="Visible browser: let me log in first (internal website)",
                    variable=vars_["manual_login"]).grid(row=len(rows) + 2, column=1, sticky="w")
    form.columnconfigure(1, weight=1)

    # ---- log + run -------------------------------------------------------
    logbox = tk.Text(root, height=12)
    logbox.pack(fill="both", expand=True, padx=8, pady=4)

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
        c["page"] = int(c["page"])
        c["image_width_cm"] = float(c["image_width_cm"])
        save_config(c)
        eps = [l.strip() for l in ep_box.get("1.0", "end").splitlines() if l.strip()]
        save_endpoints(eps)
        titles_text = case_box.get("1.0", "end-1c")
        save_case_titles([line.strip() for line in titles_text.split("\n")] if titles_text else [])
        return c, eps

    def on_run():
        try:
            c, eps = collect()
        except (ValueError, OSError) as exc:
            message = "Page must be an integer and image width a number" if isinstance(exc, ValueError) else str(exc)
            make_tee(log)(f"FAILED: {message}")
            messagebox.showerror("Error", message)
            return
        btn.config(state="disabled")

        def work():
            try:
                run_pipeline(c, eps, log, ask_login)
                root.after(0, lambda: messagebox.showinfo("Done", "Word file and screenshots created."))
            except Exception as exc:
                log(f"ERROR: {exc}")
                root.after(0, lambda message=str(exc): messagebox.showerror("Error", message))
            finally:
                root.after(0, lambda: btn.config(state="normal"))
        threading.Thread(target=work, daemon=True).start()

    btn = ttk.Button(root, text="Capture & Inject into Word", command=on_run, state="disabled")
    btn.pack(pady=6)

    status = tk.StringVar(value="Checking Microsoft Word and browser...")
    ttk.Label(root, textvariable=status).pack()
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
            status.set("Ready")
            btn.config(state="normal")
            return
        title, message, details = result
        try:
            make_tee()(f"FAILED: {message}\n{details}")
        except OSError as log_exc:
            message += f"\n\nCould not write log.log: {log_exc}"
        messagebox.showerror(title, message, parent=root)
        root.destroy()

    threading.Thread(target=check_dependencies, daemon=True).start()
    root.after(100, finish_startup)
    root.mainloop()


if __name__ == "__main__":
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
            run_pipeline(ask_login=lambda: input("Log in in the browser, then press Enter here... "))
        except Exception as exc:   # already written to the log file by run_pipeline
            sys.exit(f"ERROR: {exc}")   # friendly message instead of a traceback
    else:
        run_gui()
