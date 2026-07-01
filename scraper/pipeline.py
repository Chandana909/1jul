import logging
import time

from selenium.common.exceptions import WebDriverException

from scraper.company import CompanyResult
from scraper.search import CompanyNotFoundError, search_and_open_company
from scraper.sections import (
    scrape_balance_sheet,
    scrape_cash_flow,
    scrape_company_info,
    scrape_peers,
    scrape_pl_growth_tables,
    scrape_profit_loss,
    scrape_quarters,
    scrape_ratios,
    scrape_shareholding,
)

logger = logging.getLogger("screener_scraper")

SECTION_SCRAPERS = [
    ("info", scrape_company_info),
    ("balance_sheet", scrape_balance_sheet),
    ("profit_loss", scrape_profit_loss),
    ("cash_flow", scrape_cash_flow),
    ("ratios", scrape_ratios),
    ("quarters", scrape_quarters),
    ("shareholding", scrape_shareholding),
    ("peers", scrape_peers),
    ("pl_growth", scrape_pl_growth_tables),
]


def scrape_company(driver, company_name: str, search_attempts: int = 3) -> CompanyResult:
    result = CompanyResult(query=company_name)

    try:
        matched_name, url, match_type = search_and_open_company(
            driver, company_name, attempts=search_attempts
        )
        result.matched_name = matched_name
        result.url = url
        result.match_type = match_type
    except CompanyNotFoundError as exc:
        result.fatal_error = str(exc)
        logger.error("FATAL for '%s': %s", company_name, exc)
        return result

    for section_name, scraper_fn in SECTION_SCRAPERS:
        try:
            data = scraper_fn(driver)
            setattr(result, section_name, data)
            is_empty = not data or (isinstance(data, dict) and not data.get("rows", data))
            result.mark(section_name, "missing" if is_empty else "ok")
        except Exception as exc:
            short_msg = exc.msg if isinstance(exc, WebDriverException) and exc.msg else str(exc).split("\n")[0]
            result.mark(section_name, f"error: {short_msg}")
            logger.warning("Section '%s' failed for '%s': %s", section_name, company_name, short_msg)

    logger.info(
        "Finished '%s' (matched '%s'): %s",
        company_name, result.matched_name, result.section_status,
    )
    return result


def scrape_companies(driver, company_names, delay_between=2.5, search_attempts=3):
    """Batch mode: reuse one browser session, with a short delay between companies."""
    results = []
    for idx, name in enumerate(company_names):
        result = scrape_company(driver, name, search_attempts=search_attempts)
        results.append(result)
        if idx < len(company_names) - 1:
            time.sleep(delay_between)
    return results
