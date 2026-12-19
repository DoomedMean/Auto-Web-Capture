"""
Handler registry.

Every module in this folder is ONE capture function. A module must define:
    NAME          - short name used in the screenshot file name
    MATCH_ROLE    - "first" (position of the entry on the page) or None
    MATCH_TYPE    - value of the entry's "Type" field (ex. "dsp-abcs-request") or None
    MATCH_DIR     - optional: also require this "Dir" value ("I" incoming / "O" outgoing)
    build_regions(entry) -> list of (suffix, start_label, end_label[, from_line[, before_line]])
    from_line (optional) = start at the code line beginning with this text (ex. "SOAP")
                           inside the start_label value, instead of at the label itself
    before_line (optional) = stop before the first matching line after from_line;
                             if absent, capture through the end_label value

`entry` is a dict: {"id", "type", "dir", "labels": [all <dt> labels], "index", "count"}.
Each returned region becomes ONE screenshot, from the top of start_label
to the bottom of end_label.

Dispatch order (see pick_handler):
    1. role   -> incoming_first (first entry)
    2. type   -> dsp_abcs_request, dsp_abcs_response, ... (exact Type match)
    3. label  -> other_raw.py (entry has a Raw field)
    4. else   -> other.py

To support a new type: copy other.py, set MATCH_TYPE, edit build_regions.
"""
import importlib
import pkgutil


def has_label(entry, label):
    """Helper for handlers: is this label present in the entry?
    (defined BEFORE the auto-load below because handler modules import it)"""
    return label in entry["labels"]


_MODULES = []
_FALLBACK = None

# auto-load every module in this package so adding a file is enough
for _info in pkgutil.iter_modules(__path__):
    _mod = importlib.import_module(f"{__name__}.{_info.name}")
    if getattr(_mod, "IS_FALLBACK", False):
        _FALLBACK = _mod
    else:
        _MODULES.append(_mod)


def pick_handler(entry):
    """Return the handler module that should capture this entry."""
    # 1. position based (first / last entry of the page)
    for mod in _MODULES:
        role = getattr(mod, "MATCH_ROLE", None)
        if (role == "first" and entry["index"] == 0) or \
           (role == "last" and entry["index"] == entry["count"] - 1):
            return mod
    # 2. exact Type based (and Dir, when the handler declares MATCH_DIR)
    for mod in _MODULES:
        if getattr(mod, "MATCH_TYPE", None) == entry["type"] and \
           getattr(mod, "MATCH_DIR", entry["dir"]) == entry["dir"]:
            return mod
    # 3. entries that have a label the handler asks for (ex. other_raw -> "Raw")
    for mod in _MODULES:
        label = getattr(mod, "MATCH_LABEL", None)
        if label and has_label(entry, label):
            return mod
    # 4. everything else
    return _FALLBACK
