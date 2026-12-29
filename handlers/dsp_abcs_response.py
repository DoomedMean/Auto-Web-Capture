"""Type = dsp-abcs-response."""
from . import has_label

NAME = "dsp-abcs-response"
MATCH_TYPE = "dsp-abcs-response"


def build_regions(entry):
    end = "SEQUENCE_NUMBER" if has_label(entry, "SEQUENCE_NUMBER") else "Corellation Id"
    return [
        ("part1", "Id", end),               # screenshot 1: Id ... SEQUENCE_NUMBER
        ("part2", "!code", "isF2code"),     # screenshot 2: !code ... isF2code
    ]


def extract(entry):
    return {"reff": entry["values"].get("dspRetrievalReferenceNumber", "").strip()}
