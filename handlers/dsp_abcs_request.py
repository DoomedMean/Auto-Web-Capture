"""Type = dsp-abcs-request."""
from . import has_label

NAME = "dsp-abcs-request"
MATCH_ROLE = None
MATCH_TYPE = "dsp-abcs-request"


def build_regions(entry):
    end = "SEQUENCE_NUMBER" if has_label(entry, "SEQUENCE_NUMBER") else "Corellation Id"
    return [
        ("part1", "Id", end),               # screenshot 1: Id ... SEQUENCE_NUMBER
        ("part2", "!code", "TLBPNM"),       # screenshot 2: !code ... TLBPNM
        ("part3", "TLXUFD", "FILLER"),      # screenshot 3: TLXUFD ... FILLER
    ]
