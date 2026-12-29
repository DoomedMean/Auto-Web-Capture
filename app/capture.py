import re
from contextlib import ExitStack
from pathlib import Path
from urllib.parse import unquote, urlsplit

import handlers

from .settings import safe_name
from .startup import APP_DIR, COMPILED, launch_installed_browser
from .stop import check_stop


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
    const dtEnd = end === null ? null : dts.find(d => txt(d) === end);
    if (!dtStart) return {error: 'Start label not found in ID ' + id + ': ' + start};
    if (end !== null && !dtEnd) return {error: 'End label not found in ID ' + id + ': ' + end};
    const ddEnd = dtEnd ? (dtEnd.nextElementSibling || dtEnd) : entry;
    // 3. region = top of start label ... bottom of end value or entry, full entry width
    let top = dtStart.getBoundingClientRect().top;
    let horizontal = entry.getBoundingClientRect();
    // optional: start at the code line that begins with `fromLine` (ex. "SOAP") inside the start value
    const lines = [...(dtStart.nextElementSibling || dtStart).querySelectorAll('.line')];
    let startIndex = -1;
    if (fromLine) {
        startIndex = lines.findIndex(l => {
            const text = txt(l).replace(/\\s+/g, ' ').replace(/^\\d+\\s*/, '');
            if (fromLine === 'SOAP' || fromLine === 'XMLNSC') {
                const match = /^(SOAP|XMLNSC)(?:\\s|:|$)/i.exec(text);
                return match && match[1].toUpperCase() === fromLine;
            }
            return text.startsWith(fromLine);
        });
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
        const raw = dts.find(d => txt(d) === 'Raw');
        const rawLines = raw && raw.nextElementSibling ? [...raw.nextElementSibling.querySelectorAll('.line')] : [];
        const rawFormat = rawLines.map(line => txt(line).replace(/^\\d+\\s*/, ''))
            .map(line => /^(SOAP|XMLNSC)(?:\\s|:|$)/i.exec(line))
            .find(match => match);
        return {id: input ? input.value.trim() : '', type: val('Type'), dir: val('Dir'),
                source: val('Source'),
                labels: dts.map(txt),
                raw_format: rawFormat ? rawFormat[1].toUpperCase() : '',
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
        data = {"reff": entries[0]["values"].get("retrievalReferenceNumber", "")}
        is_bds = entries[0]["type"] == "dsp-abcs-request"
        for e in entries:
            check_stop(stop)
            handler = handlers.pick_handler(e)            # incoming / outgoing / by type / other
            handler_name = "incoming" if handler is handlers.other and e["index"] == 0 else handler.NAME
            log(f"ID {e['id']} type '{e['type']}' -> handler {handler_name}")
            if hasattr(handler, "extract") and (
                handler is not handlers.dsp_abcs_response or (is_bds and not data.get("reff"))
            ):
                data.update(handler.extract(e))
            for region in handler.build_regions(e):
                check_stop(stop)
                suffix, start, end = region[:3]
                from_line = region[3] if len(region) > 3 else None   # optional 4th item: start at this code line
                before_line = region[4] if len(region) > 4 else None
                region = page.evaluate(JS_FIND_REGION, [e["id"], start, end, from_line, before_line])
                if "error" in region:
                    raise RuntimeError(f"ID {e['id']} ({handler_name}): {region['error']}")
                # small padding so borders are not cut (no top padding when starting at a code line)
                pad_top = 0 if from_line else 4
                clip = {
                    "x": max(region["x"] - 4, 0), "y": max(region["y"] - pad_top, 0),
                    "width": region["width"] + 8,
                    "height": region["height"] + pad_top + (0 if region["endsBeforeLine"] or end is None else 4),
                }
                parts = split_capture_clip(clip, cfg.get("_max_image_aspect_ratio"), region.get("breaks", []))
                for part_no, part in enumerate(parts, 1):
                    check_stop(stop)
                    shot_no += 1
                    part_suffix = f"{suffix}_part{part_no:02d}" if len(parts) > 1 else suffix
                    target = out_dir / (safe_name(f"{shot_no:02d}_{e['id']}_{handler_name}_{part_suffix}") + ".png")
                    page.screenshot(path=str(target), clip=part, full_page=True)
                    check_stop(stop)
                    log(f"  saved {target.name}")
                    paths.append(target)
    return paths, data
