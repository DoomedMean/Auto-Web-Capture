"""Any entry (not first/last/dsp) that has a Raw field, ex. Type = http://*: Id ... Corellation Id, then SOAP of Raw."""

NAME = "other_raw"
MATCH_ROLE = None
MATCH_TYPE = None
MATCH_LABEL = "Raw"   # picked when the entry has this label (checked after role and Type)


def build_regions(entry):
    return [
        ("header", "Id", "Corellation Id"),         # Raw entries have no !code, so stop at Corellation Id
        ("soap_raw", "Raw", "Raw", "SOAP"),         # only the SOAP part of Raw, not the whole Raw
    ]
