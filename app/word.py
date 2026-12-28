import io
import json
import math
import os
import re
import subprocess
from copy import deepcopy

from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image

from .stop import check_stop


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
            if re.search(r"\bref{0,3}\s*:\s*x{3,}\b", par.text, re.IGNORECASE):
                replace_in_paragraph(par, par.text, remark)
                log("Updated the case remark.")
                return
    log("WARNING: 'reff: xxx' placeholder not found in the expected-result row.")
