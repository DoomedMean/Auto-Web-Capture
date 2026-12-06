"""Incoming (FIRST entry on the page), ex. iso-8583-qris request."""
from . import has_label

NAME = "incoming"
MATCH_ROLE = "first"
MATCH_TYPE = None


def build_regions(entry):
    # Screenshot: Id, Type, Dir, Source, Code, Request Time ... reservedForPrivateUse4, !mid, !code
    end = "!code" if has_label(entry, "!code") else "Corellation Id"
    return [("detail", "Id", end)]


def extract(entry):
    """Values pulled from the incoming message and written into the Word file.
    reff = retrievalReferenceNumber -> replaces 'xxxxxxxx' in 'Transaksi berhasil, reff: xxxxxxxx'."""
    return {"reff": entry["values"].get("retrievalReferenceNumber", "")}
