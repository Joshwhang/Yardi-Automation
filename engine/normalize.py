import re


def normalize_address(address):
    if not address:
        return ""
    no_punct = re.sub(r"[.,]", "", address)
    collapsed = re.sub(r"\s+", " ", no_punct.strip())
    return collapsed.casefold()
