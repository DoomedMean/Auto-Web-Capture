"""Fallback for every entry not handled by another file and without Raw: Id ... !code."""

IS_FALLBACK = True   # tells the registry this is the "else" handler
NAME = "other"
MATCH_ROLE = None
MATCH_TYPE = None


def build_regions(entry):
    return [("header", "Id", "!code")]       # Id ... !code
