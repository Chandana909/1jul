import logging
import random
import time

from selenium.common.exceptions import StaleElementReferenceException, TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

logger = logging.getLogger("screener_scraper")

HOME_URL = "https://www.screener.in/"
SEARCH_EVERYWHERE_PREFIX = "Search everywhere"


class CompanyNotFoundError(Exception):
    pass


def _find_visible_search_input(driver):
    candidates = driver.find_elements(By.CSS_SELECTOR, "input[placeholder='Search for a company']")
    for el in candidates:
        if el.is_displayed():
            return el
    raise CompanyNotFoundError("Could not locate a visible company search box on the page.")


def _type_like_human(element, text):
    element.click()
    element.clear()
    for ch in text:
        element.send_keys(ch)
        time.sleep(random.uniform(0.04, 0.13))


def _get_suggestions(driver, search_input):
    container = search_input.find_element(By.XPATH, "./ancestor::div[contains(@class,'dropdown-typeahead')]")
    items = container.find_elements(By.CSS_SELECTOR, "ul.dropdown-content li")
    return [i for i in items if not i.text.strip().startswith(SEARCH_EVERYWHERE_PREFIX)], container


def _pick_best_match(items, query):
    query_norm = query.strip().lower()
    for item in items:
        name = item.text.strip().lower()
        name_no_suffix = name.replace(" ltd", "").replace(".", "").strip()
        if name == query_norm or name_no_suffix == query_norm:
            return item, "exact"
    if items:
        return items[0], "first-suggestion"
    return None, None


def search_and_open_company(driver, company_name: str, attempts: int = 3, search_box_timeout: int = 15):
    """Type company_name into Screener's live search box, pick the best match, and
    navigate to its company page. Returns (matched_name, matched_url, match_type).

    Raises CompanyNotFoundError if no match could be found after retries.
    """
    last_error = None
    for attempt in range(1, attempts + 1):
        try:
            driver.get(HOME_URL)
            wait = WebDriverWait(driver, search_box_timeout)
            wait.until(lambda d: _find_visible_search_input(d) is not None)
            search_input = _find_visible_search_input(driver)

            _type_like_human(search_input, company_name)

            wait.until(
                lambda d: len(_get_suggestions(d, search_input)[0]) > 0
            )
            time.sleep(0.4)

            items, _container = _get_suggestions(driver, search_input)
            if not items:
                raise CompanyNotFoundError(f"No suggestions returned for '{company_name}'.")

            chosen, match_type = _pick_best_match(items, company_name)
            if chosen is None:
                raise CompanyNotFoundError(f"No usable suggestion for '{company_name}'.")

            matched_name = chosen.text.strip()
            chosen.click()

            WebDriverWait(driver, 20).until(EC.url_contains("/company/"))
            WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.ID, "top")))
            time.sleep(0.5)

            logger.info(
                "Search '%s' -> selected '%s' (%s match) -> %s",
                company_name, matched_name, match_type, driver.current_url,
            )
            return matched_name, driver.current_url, match_type

        except (TimeoutException, StaleElementReferenceException, CompanyNotFoundError) as exc:
            last_error = exc
            logger.warning(
                "Search attempt %d/%d for '%s' failed: %s", attempt, attempts, company_name, exc
            )
            time.sleep(1.5)

    raise CompanyNotFoundError(
        f"Could not find/select company '{company_name}' after {attempts} attempts: {last_error}"
    )
