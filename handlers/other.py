"""Capture the first incoming entry and entries without a more specific handler."""

from . import has_label

IS_FALLBACK = True   # tells the registry this is the "else" handler
NAME = "other"
MATCH_TYPE = None


def build_regions(entry):
    suffix = "detail" if entry["index"] == 0 else "header"
    end = "!code" if has_label(entry, "!code") else None
    return [(suffix, "Id", end)]
