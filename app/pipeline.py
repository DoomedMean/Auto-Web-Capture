import math
import os
import shutil
import tempfile
import traceback
from datetime import datetime
from pathlib import Path

from docx import Document

from . import settings
from .capture import take_screenshots
from .settings import (DEFAULT_CONFIG, image_dimension, load_case_titles, load_config,
                       load_custom_css, load_endpoints, load_remarks, output_filename, safe_name)
from .startup import APP_DIR
from .stop import StopRequested, check_stop
from .word import (apply_title, case_row, enable_field_updates_on_open, ensure_case_tables,
                   fill_remark, inject_images, select_case_tables, set_case_title,
                   update_toc_page_numbers)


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
    if settings.ENDPOINTS_FILE.exists():
        shutil.copy2(settings.ENDPOINTS_FILE, project_dir / settings.ENDPOINTS_FILE.name)   # keep the endpoints used for this run
    if settings.CASES_FILE.exists():
        shutil.copy2(settings.CASES_FILE, project_dir / settings.CASES_FILE.name)
    if settings.REMARKS_FILE.exists():
        shutil.copy2(settings.REMARKS_FILE, project_dir / settings.REMARKS_FILE.name)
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
