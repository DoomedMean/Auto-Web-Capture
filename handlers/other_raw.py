"""Capture the header and SOAP or XMLNSC section of a Raw field."""

NAME = "other_raw"
MATCH_TYPE = None
MATCH_LABEL = "Raw"   # picked when the entry has this label (checked after first entry and Type)


def build_regions(entry):
    raw_format = entry.get("raw_format") or "SOAP"
    return [
        ("header", "Id", "Corellation Id"),         # Raw entries have no !code, so stop at Corellation Id
        (f"{raw_format.lower()}_raw", "Raw", "Raw", raw_format, "LOG"), # stop before LOG when present
    ]
