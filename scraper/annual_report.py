import logging
import re
import urllib.request
from pathlib import Path

from selenium.common.exceptions import NoSuchElementException
from selenium.webdriver.common.by import By

logger = logging.getLogger("screener_scraper")

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)
YEAR_RE = re.compile(r"Financial Year\s+(\d{4})")
DEFAULT_CACHE_DIR = Path(__file__).resolve().parent.parent / "pdf_cache"


def list_annual_report_links(driver):
    """Return [(fiscal_year:int, pdf_url:str), ...] sorted most-recent first."""
    try:
        container = driver.find_element(By.CSS_SELECTOR, "div.documents.annual-reports")
    except NoSuchElementException:
        return []

    links = []
    for a in container.find_elements(By.CSS_SELECTOR, "ul.list-links a"):
        href = a.get_attribute("href")
        text = a.text.strip()
        match = YEAR_RE.search(text)
        if href and match:
            links.append((int(match.group(1)), href))

    links.sort(key=lambda pair: pair[0], reverse=True)
    return links


def download_pdf(url, symbol, fiscal_year, cache_dir=DEFAULT_CACHE_DIR):
    """Download an annual report PDF with on-disk caching. Returns the local Path."""
    company_dir = Path(cache_dir) / symbol
    company_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = company_dir / f"{fiscal_year}.pdf"

    if pdf_path.exists() and pdf_path.stat().st_size > 0:
        logger.info("Using cached annual report: %s", pdf_path)
        return pdf_path

    logger.info("Downloading annual report FY%s from %s", fiscal_year, url)
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = resp.read()

    pdf_path.write_bytes(data)
    return pdf_path


def get_recent_annual_reports(driver, symbol, num_years=4, cache_dir=DEFAULT_CACHE_DIR):
    """Download (with caching) the most recent `num_years` annual report PDFs.

    Returns [(fiscal_year, local_path), ...]. Any individual year that fails to
    download is skipped (logged), never raised - one bad PDF shouldn't abort scraping.
    """
    links = list_annual_report_links(driver)[:num_years]
    results = []
    for fiscal_year, url in links:
        try:
            path = download_pdf(url, symbol, fiscal_year, cache_dir=cache_dir)
            results.append((fiscal_year, path))
        except Exception as exc:
            logger.warning("Failed to download annual report FY%s for %s: %s", fiscal_year, symbol, exc)
    return results
