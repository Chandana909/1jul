import re

_NUMBER_RE = re.compile(r"-?\d[\d,]*\.?\d*")


def clean_number(text):
    """Parse a Screener.in table cell into a float, or None if not a real value.

    Handles: thousands commas, %, Rs./Cr. prefixes, parentheses-as-negative,
    trailing +/- expand markers, blank/em-dash cells.
    """
    if text is None:
        return None
    text = text.strip()
    if text in ("", "-", "--", "—", "NA", "N/A"):
        return None

    negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()")
    text = text.replace("₹", "").replace("Rs.", "").replace("Cr.", "")
    text = text.replace("%", "").replace(",", "")
    text = text.rstrip("+-").strip()

    match = _NUMBER_RE.search(text)
    if not match:
        return None
    try:
        value = float(match.group())
    except ValueError:
        return None
    return -value if negative else value


def clean_label(text):
    if text is None:
        return ""
    return text.strip().rstrip("+-").strip()
