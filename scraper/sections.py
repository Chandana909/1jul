import logging
import time

from selenium.common.exceptions import NoSuchElementException, StaleElementReferenceException
from selenium.webdriver.common.by import By

from scraper.parse_utils import clean_label, clean_number

logger = logging.getLogger("screener_scraper")


def _section(driver, section_id):
    return driver.find_element(By.ID, section_id)


def _expand_section(driver, section_id, passes=2):
    """Scroll the section into view, then click all expand buttons inside its
    first table (two passes so nested '+' rows like 'Material Cost % +' also
    expand after their parent is revealed on the first pass).
    """
    for _ in range(passes):
        try:
            sec = driver.find_element(By.ID, section_id)
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", sec)
            time.sleep(0.4)
            table = sec.find_elements(By.TAG_NAME, "table")[0]
            btns = table.find_elements(By.CSS_SELECTOR, "button.button-plain")
            for btn in btns:
                try:
                    driver.execute_script("arguments[0].click();", btn)
                    time.sleep(0.3)
                except (NoSuchElementException, StaleElementReferenceException):
                    continue
        except Exception:
            continue
        time.sleep(0.8)


def parse_trend_table(table):
    """Parse a Screener multi-period table (first row = periods, first cell of each
    data row = label) into {"periods": [...], "rows": {label: {period: value}}}.
    """
    trs = table.find_elements(By.TAG_NAME, "tr")
    if not trs:
        return {"periods": [], "rows": {}}

    header_cells = trs[0].find_elements(By.XPATH, "./th|./td")
    periods = [clean_label(c.text) for c in header_cells[1:]]

    rows = {}
    for tr in trs[1:]:
        cells = tr.find_elements(By.XPATH, "./th|./td")
        if not cells:
            continue
        label = clean_label(cells[0].text)
        if not label:
            continue
        values = [clean_number(c.text) for c in cells[1:]]
        period_map = dict(zip(periods, values))
        rows[label] = period_map
    return {"periods": periods, "rows": rows}


def scrape_trend_section(driver, section_id, expand=False, table_index=0):
    if expand:
        _expand_section(driver, section_id)
    sec = _section(driver, section_id)
    tables = sec.find_elements(By.TAG_NAME, "table")
    if not tables:
        raise NoSuchElementException(f"No table found in #{section_id}")
    table = tables[table_index]
    return parse_trend_table(table)


def scrape_balance_sheet(driver):
    return scrape_trend_section(driver, "balance-sheet", expand=True)


def scrape_profit_loss(driver):
    """Expand the P&L table in two phases (top-level '+' rows, then nested
    'Material Cost % +') so that logged-in rows like Employee Cost %, Material
    Cost %, and 'Other income normal' appear, then parse once stable.
    """
    sec = driver.find_element(By.ID, "profit-loss")
    table = sec.find_elements(By.TAG_NAME, "table")[0]

    # One pass: expand all collapsed "+" rows.  A second pass would toggle them
    # back to collapsed, so we deliberately stop here.  The required fields
    # (Employee Cost %, Material Cost %, Other income normal, etc.) all appear
    # after a single expansion of the four top-level rows.
    btns = table.find_elements(By.CSS_SELECTOR, "button.button-plain")
    for btn in btns:
        try:
            driver.execute_script("arguments[0].click();", btn)
            time.sleep(0.4)
        except (NoSuchElementException, StaleElementReferenceException):
            continue
    time.sleep(1.5)

    # Second pass: expand any NEW nested "+" rows that appeared (e.g. Material
    # Cost % +) WITHOUT re-clicking the now-"-" buttons that would collapse them.
    # We only click buttons whose row text still contains "+".
    for btn in table.find_elements(By.CSS_SELECTOR, "button.button-plain"):
        try:
            row_label = btn.find_element(By.XPATH, "./ancestor::tr[1]//td[1]").text
            if "+" in row_label:
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(0.4)
        except (NoSuchElementException, StaleElementReferenceException):
            continue
    time.sleep(1.0)

    return parse_trend_table(table)


def scrape_cash_flow(driver):
    return scrape_trend_section(driver, "cash-flow", expand=True)


def scrape_ratios(driver):
    return scrape_trend_section(driver, "ratios", expand=True)


def scrape_quarters(driver):
    return scrape_trend_section(driver, "quarters", expand=True)


def scrape_shareholding(driver):
    return scrape_trend_section(driver, "shareholding", expand=True, table_index=0)


def scrape_peers(driver):
    sec = _section(driver, "peers")
    tables = sec.find_elements(By.TAG_NAME, "table")
    if not tables:
        raise NoSuchElementException("No peers table found")
    table = tables[0]
    trs = table.find_elements(By.TAG_NAME, "tr")
    if not trs:
        return {"headers": [], "rows": []}

    header_cells = trs[0].find_elements(By.XPATH, "./th|./td")
    headers = [clean_label(c.text) for c in header_cells]

    rows = []
    for tr in trs[1:]:
        cells = tr.find_elements(By.XPATH, "./th|./td")
        if not cells:
            continue
        record = {}
        for idx, cell in enumerate(cells):
            if idx >= len(headers):
                break
            key = headers[idx] or f"col{idx}"
            text = cell.text.strip()
            if key.lower() in ("name", "s.no."):
                record[key] = text
            else:
                record[key] = clean_number(text)
        if record:
            rows.append(record)
    return {"headers": headers, "rows": rows}


def scrape_pl_growth_tables(driver):
    """Scrape the small CAGR/ROE summary tables alongside the main P&L trend table
    (Compounded Sales Growth, Compounded Profit Growth, Stock Price CAGR, Return on Equity).
    """
    sec = _section(driver, "profit-loss")
    tables = sec.find_elements(By.TAG_NAME, "table")
    out = {}
    for table in tables[1:]:
        trs = table.find_elements(By.TAG_NAME, "tr")
        if not trs:
            continue
        title = clean_label(trs[0].text)
        metrics = {}
        for tr in trs[1:]:
            cells = tr.find_elements(By.XPATH, "./th|./td")
            if len(cells) < 2:
                continue
            period = clean_label(cells[0].text).rstrip(":")
            metrics[period] = clean_number(cells[1].text)
        if title:
            out[title] = metrics
    return out


def scrape_company_info(driver):
    info = {}
    try:
        top = _section(driver, "top")
    except NoSuchElementException:
        return info

    try:
        info["name"] = top.find_element(By.TAG_NAME, "h1").text.strip()
    except NoSuchElementException:
        info["name"] = None

    try:
        for link in top.find_elements(By.TAG_NAME, "a"):
            text = link.text.strip()
            if text.startswith("BSE:"):
                info["bse_code"] = text.replace("BSE:", "").strip()
            elif text.startswith("NSE:"):
                info["nse_symbol"] = text.replace("NSE:", "").strip()
    except StaleElementReferenceException:
        pass

    label_to_key = {
        "Market Cap": "market_cap_cr",
        "Current Price": "current_price",
        "High / Low": "high_low",
        "Stock P/E": "stock_pe",
        "Book Value": "book_value",
        "Dividend Yield": "dividend_yield_pct",
        "ROCE": "roce_pct",
        "ROE": "roe_pct",
        "Face Value": "face_value",
    }
    try:
        ratio_items = top.find_elements(By.CSS_SELECTOR, "#top-ratios li")
        for li in ratio_items:
            spans = li.find_elements(By.TAG_NAME, "span")
            if len(spans) >= 2:
                label = clean_label(spans[0].text)
                value_text = spans[1].text.strip()
                key = label_to_key.get(label)
                if key:
                    info[key] = value_text if key == "high_low" else clean_number(value_text)
    except (NoSuchElementException, StaleElementReferenceException):
        pass

    return info
