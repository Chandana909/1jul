import logging
import re

from pypdf import PdfReader

logger = logging.getLogger("screener_scraper")


def _normalize_whitespace(text):
    """Collapse runs of spaces/tabs to a single space (pypdf inserts literal tab
    characters between words inconsistently, which breaks any regex/substring
    match that uses a literal space). Newlines are preserved since several
    parsers split on lines.
    """
    return re.sub(r"[ \t]+", " ", text)


def extract_pages_text(pdf_path):
    """Return a list of per-page extracted text (index = page number), with
    intra-line whitespace normalized.
    """
    reader = PdfReader(str(pdf_path))
    pages = []
    for page in reader.pages:
        try:
            text = page.extract_text() or ""
        except Exception as exc:
            logger.warning("Failed to extract text from a page in %s: %s", pdf_path, exc)
            text = ""
        pages.append(_normalize_whitespace(text))
    return pages


def find_pages(pages_text, *keywords):
    """Return page indices (0-based) whose text contains ALL given keywords (case-insensitive)."""
    matches = []
    lowered_keywords = [k.lower() for k in keywords]
    for idx, text in enumerate(pages_text):
        lowered = text.lower()
        if all(k in lowered for k in lowered_keywords):
            matches.append(idx)
    return matches


def find_pages_any(pages_text, *keywords):
    """Return page indices (0-based) whose text contains ANY of the given keywords."""
    matches = []
    lowered_keywords = [k.lower() for k in keywords]
    for idx, text in enumerate(pages_text):
        lowered = text.lower()
        if any(k in lowered for k in lowered_keywords):
            matches.append(idx)
    return matches
