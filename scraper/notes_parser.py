"""Field extraction from annual report PDF text.

Every extractor returns (value: float | None, source_note: str). value is only
ever a number when the surrounding structure was recognized with reasonable
confidence; otherwise it's None with a source_note explaining why, so the
Excel writer can attach an honest provenance comment instead of guessing.

Annual reports contain both Standalone and Consolidated financial statements
with separate (different!) note numbers and figures. Since the rest of this
project sources Screener data from the "consolidated" view, every extractor
here prefers a Consolidated-tagged page when one exists, but falls back to
Standalone for notes that are conventionally only disclosed once (e.g.
Auditor Remuneration is typically a standalone-only note). The chosen basis
is always recorded in the source_note.
"""
import re

from scraper.pdf_extract import find_pages, find_pages_any

NUM_TOKEN = r"-?\(?[\d][\d,]*\)?"
# Tolerant variant: tables use a lone dash to mean zero in a cell, which has no
# digit at all and won't match NUM_TOKEN - needed when a regex must consume a
# *fixed count* of cells (e.g. a Total row) where some cells may legitimately be 0.
TOKEN_OR_DASH = r"(?:\(?-?[\d][\d,]*\)?|[-–—](?!\d))"


def _clean_num(token):
    token = token.strip()
    if token in ("-", "", "–", "—"):
        return 0.0
    negative = token.startswith("(") and token.endswith(")")
    token = token.strip("()").replace(",", "")
    try:
        value = float(token)
    except ValueError:
        return None
    return -value if negative else value


def _tag_basis(text):
    lowered = text.lower()
    if "consolidated financial statement" in lowered:
        return "Consolidated"
    if "standalone financial statement" in lowered:
        return "Standalone"
    return "Unknown"


def _order_consolidated_first(pages_text, candidate_pages):
    """Stable-sort candidate page indices so Consolidated-tagged pages come first."""
    return sorted(candidate_pages, key=lambda idx: 0 if _tag_basis(pages_text[idx]) == "Consolidated" else 1)


def parse_contingent_liabilities(pages_text):
    """Sum '(A) Claims...' + '(B) Guarantees...' sub-items under the Contingent
    Liabilities sub-heading, excluding the separate Commitments block.
    """
    candidate_pages = _order_consolidated_first(pages_text, find_pages(pages_text, "contingent liabilit"))
    subitem_re = re.compile(
        rf"^\(\s*[ivx]+\s*\)\s*.*?({NUM_TOKEN})\s+({NUM_TOKEN})\s*$",
        re.IGNORECASE,
    )

    for page_idx in candidate_pages:
        text = pages_text[page_idx] + "\n" + (pages_text[page_idx + 1] if page_idx + 1 < len(pages_text) else "")
        basis = _tag_basis(pages_text[page_idx])
        start_match = re.search(r"\(\s*I\s*\)\s*Contingent Liabilit", text)
        end_match = re.search(r"\(\s*II\s*\)\s*Commitments", text)
        if not start_match:
            continue
        section = text[start_match.end():end_match.start()] if end_match else text[start_match.end():start_match.end() + 2000]

        total = 0.0
        found_any = False
        for line in section.splitlines():
            m = subitem_re.match(line.strip())
            if m:
                value = _clean_num(m.group(1))
                if value is not None:
                    total += value
                    found_any = True

        if found_any:
            return total, f"Auto-extracted: Contingent Liabilities note ({basis}), p.{page_idx + 1} (sum of Claims + Guarantees sub-items)"

    return None, "N/A - Contingent Liabilities note not found or structure not recognized"


HEADING_RE = re.compile(r"(payment to.{0,15}auditor|auditor.{0,15}remuneration)", re.IGNORECASE)
NEXT_NOTE_RE = re.compile(r"\n\s*\d+\.\s+[A-Z]")
ITEM_LINE_RE = re.compile(rf"^([A-Za-z(].*?)\s+({NUM_TOKEN})(?:\s+{NUM_TOKEN})?\s*$")


def parse_auditor_remuneration(pages_text):
    """Disclosure format varies a lot by company:
    - dedicated numbered sub-note ('30.1 Payment to Auditors as:') with lettered
      items ending in an explicit 'Total' line (most precise - use it directly);
    - itemized breakdown with NO 'Total' label at all, just an unlabeled summary
      row (sum the itemized lines ourselves instead);
    - a single one-line item inside a larger Other Expenses breakup table.
    All three are handled by: find the heading, capture text up to the next
    numbered note, prefer an explicit 'Total' line if present, else sum every
    other text-labeled line in that window (one heading match = one note, so
    this can't accidentally pull in a different table).
    """
    candidates = find_pages_any(
        pages_text, "payment to auditor", "auditors' remuneration", "auditor remuneration", "remuneration to auditor"
    )
    candidate_pages = _order_consolidated_first(pages_text, candidates)

    for page_idx in candidate_pages:
        text = pages_text[page_idx]
        basis = _tag_basis(text)
        heading_match = HEADING_RE.search(text)
        if not heading_match:
            continue

        # Priority 1: numbers directly on the heading line (this is a single-row
        # item inside a larger table - grab the current-year figure immediately,
        # never look at the broader window Total which belongs to the outer table).
        same_line_end = text.find("\n", heading_match.end())
        same_line = text[heading_match.start():same_line_end if same_line_end != -1 else heading_match.end() + 100]
        same_line_numbers = [n for n in re.findall(NUM_TOKEN, same_line) if _clean_num(n) is not None]
        if same_line_numbers:
            value = _clean_num(same_line_numbers[0])
            if value is not None:
                return value, f"Auto-extracted: Auditor Remuneration line item ({basis}), p.{page_idx + 1} (within Other Expenses breakup)"

        # Priority 2: dedicated sub-note with an explicit 'Total' label.
        boundary_match = NEXT_NOTE_RE.search(text, heading_match.end())
        window_end = boundary_match.start() if boundary_match else heading_match.end() + 1000
        window = text[heading_match.end():window_end]

        total_match = re.search(rf"^\s*Total\s+({NUM_TOKEN})", window, re.IGNORECASE | re.MULTILINE)
        if total_match:
            value = _clean_num(total_match.group(1))
            if value is not None:
                return value, f"Auto-extracted: Auditor Remuneration note ({basis}), p.{page_idx + 1} (explicit Total line)"

        total = 0.0
        found_any = False
        for line in window.splitlines():
            # pypdf sometimes misreads a table's vertical border ("|") as a
            # stray standalone "I"/"l" character between/around numbers.
            stripped = re.sub(r"(?<=\s)[Il|](?=\s)", " ", line.strip()).strip()
            stripped = re.sub(r"\s+", " ", stripped)
            m = ITEM_LINE_RE.match(stripped)
            if not m:
                continue
            label = m.group(1).strip().lower()
            if label == "total" or not re.search(r"[a-z]{2,}", label):
                # "total" itself, or a leftover stray single-letter token
                # (e.g. a misread table border) masquerading as a label.
                continue
            value = _clean_num(m.group(2))
            if value is not None:
                total += value
                found_any = True
        if found_any:
            return total, f"Auto-extracted: Auditor Remuneration note ({basis}), p.{page_idx + 1} (summed itemized lines - no explicit Total label found)"

    return None, "N/A - Auditor Remuneration note not found or structure not recognized"


def parse_breakup_line(pages_text, note_keywords, label_aliases):
    """Generic lookup for a single labeled row inside a standard notes breakup
    table (e.g. Other Expenses, Other Current Liabilities schedules).
    """
    candidates = find_pages_any(pages_text, *note_keywords)
    candidate_pages = _order_consolidated_first(pages_text, candidates)
    for page_idx in candidate_pages:
        text = pages_text[page_idx]
        basis = _tag_basis(text)
        for line in text.splitlines():
            stripped = line.strip()
            lowered = stripped.lower()
            if any(alias.lower() in lowered for alias in label_aliases):
                numbers = [n for n in re.findall(NUM_TOKEN, stripped) if _clean_num(n) is not None]
                if numbers:
                    value = _clean_num(numbers[0])
                    if value is not None:
                        return value, f"Auto-extracted ({basis}): p.{page_idx + 1}, line matching '{label_aliases[0]}'"

    return None, f"N/A - '{label_aliases[0]}' not found in Annual Report notes"


def _parse_ageing_total_row(page_text):
    """Find the 'Total' row of an Ind AS ageing-bucket table and return the sum
    of the 3 buckets immediately preceding the grand total (these are always
    '1-2 years', '2-3 years', 'More than 3 years' in this mandated Schedule III
    format, regardless of whether the table also has a 'Not Due' column or how
    the under-1-year range is split - that variation happens earlier in the row).
    Returns None if fewer than 5 numbers are found (not enough to be this table).
    """
    total_match = re.search(rf"^\s*Total\s+((?:{TOKEN_OR_DASH}\s+){{4,8}}{TOKEN_OR_DASH})\s*$", page_text, re.IGNORECASE | re.MULTILINE)
    if not total_match:
        return None

    values = [_clean_num(n) for n in re.findall(TOKEN_OR_DASH, total_match.group(1))]
    if None in values or len(values) < 5:
        return None

    return sum(values[-4:-1])


def parse_ageing_schedule(pages_text):
    """Returns dict: debtors_over_1yr, creditors_over_1yr, disputed_trade_receivable
    (each a (value, source_note) pair).
    """
    results = {}

    receivable_candidates = find_pages_any(
        pages_text, "trade receivables ageing", "ageing of trade receivable", "ageing of the trade receivable"
    )
    receivable_pages = _order_consolidated_first(pages_text, receivable_candidates)
    debtors_value, debtors_note = None, "N/A - Trade Receivables ageing schedule not found"
    for page_idx in receivable_pages:
        basis = _tag_basis(pages_text[page_idx])
        over_1yr = _parse_ageing_total_row(pages_text[page_idx])
        if over_1yr is not None:
            debtors_value = over_1yr
            debtors_note = f"Auto-extracted: Trade Receivables Ageing note ({basis}), p.{page_idx + 1} (sum of 1-2yr/2-3yr/>3yr buckets)"
            break
    results["debtors_over_1yr"] = (debtors_value, debtors_note)

    payable_candidates = find_pages_any(
        pages_text, "trade payables ageing", "ageing of trade payable", "ageing of the trade payable"
    )
    payable_pages = _order_consolidated_first(pages_text, payable_candidates)
    creditors_value, creditors_note = None, "N/A - Trade Payables ageing schedule not found"
    for page_idx in payable_pages:
        basis = _tag_basis(pages_text[page_idx])
        over_1yr = _parse_ageing_total_row(pages_text[page_idx])
        if over_1yr is not None:
            creditors_value = over_1yr
            creditors_note = f"Auto-extracted: Trade Payables Ageing note ({basis}), p.{page_idx + 1} (sum of 1-2yr/2-3yr/>3yr buckets)"
            break
    results["creditors_over_1yr"] = (creditors_value, creditors_note)

    disputed_value, disputed_note = None, "N/A - Disputed Trade Receivables not separately found"
    for page_idx in receivable_pages:
        text = pages_text[page_idx]
        basis = _tag_basis(text)
        m = re.search(
            rf"(?<!Un)(?<!un)[Dd]isputed Trade Receivables.{{0,80}}considered good\s+((?:{TOKEN_OR_DASH}\s+){{4,8}}{TOKEN_OR_DASH})",
            text, re.IGNORECASE | re.DOTALL,
        )
        if m:
            numbers = [_clean_num(n) for n in re.findall(TOKEN_OR_DASH, m.group(1))]
            if numbers and numbers[-1] is not None:
                disputed_value = numbers[-1]
                disputed_note = f"Auto-extracted: Trade Receivables Ageing note ({basis}), p.{page_idx + 1} (Disputed - considered good, total column)"
                break
    results["disputed_trade_receivable"] = (disputed_value, disputed_note)

    return results


def locate_related_party_note(pages_text):
    """Tier 3: locate the Related Party Disclosures note but never auto-sum
    its sub-tables (too many counterparty categories with no consistent
    total). Returns (note_number_or_None, page_number_or_None, basis_or_None).
    """
    candidates = find_pages(pages_text, "related part")  # stem matches Party/Parties
    candidate_pages = _order_consolidated_first(pages_text, candidates)

    for page_idx in candidate_pages:
        text = pages_text[page_idx]
        m = re.search(r"(\d+)\.\s*Related Part", text, re.IGNORECASE)
        if m:
            return m.group(1), page_idx + 1, _tag_basis(text)

    if candidate_pages:
        page_idx = candidate_pages[0]
        return None, page_idx + 1, _tag_basis(pages_text[page_idx])
    return None, None, None
