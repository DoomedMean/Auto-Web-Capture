"""Outgoing (LAST entry on the page), ex. iso-8583-qris response."""
from . import has_label

NAME = "outgoing"
MATCH_ROLE = "last"
MATCH_TYPE = None


def build_regions(entry):
    # Same layout as the incoming message: from Id down to !code
    end = "!code" if has_label(entry, "!code") else "Corellation Id"
    return [("detail", "Id", end)]
