import json
import math
import os
import re
from copy import deepcopy
from pathlib import Path

from .startup import APP_DIR, COMPILED

DATA_DIR = Path(os.environ["LOCALAPPDATA"]) / "AutoWebCapture" if COMPILED else APP_DIR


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
