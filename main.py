import argparse
import csv
import logging
import sys
import time
from pathlib import Path

from selenium.common.exceptions import WebDriverException

from scraper.annual_report_pipeline import get_annual_report_data
from scraper.driver import build_driver
from scraper.login import login_if_configured
from scraper.pipeline import scrape_company
from scraper.template_excel_writer import write_template_workbook

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("screener_scraper")


def read_company_list(csv_path):
    names = []
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        for row in reader:
            if not row:
                continue
            value = row[0].strip()
            if not value or value.lower() in ("company", "company_name", "name"):
                continue
            names.append(value)
    return names


def _scrape_one(driver, name, fetch_annual_reports, num_annual_report_years):
    """Scrape one company with its annual reports. Returns (result, annual_data)."""
    result = scrape_company(driver, name)
    symbol = result.info.get("nse_symbol") or result.info.get("bse_code")
    if fetch_annual_reports and symbol and not result.fatal_error:
        try:
            annual_data = get_annual_report_data(driver, symbol, num_years=num_annual_report_years)
        except Exception as exc:
            logger.warning("Annual report extraction failed for %s: %s", name, exc)
            annual_data = {}
    else:
        annual_data = {}
    return result, annual_data


def scrape_companies_with_annual_reports(headless, company_names, delay_between=2.5, fetch_annual_reports=True, num_annual_report_years=4):
    """Scrape each company with its annual reports. Restarts the browser between
    companies so Chrome never stays open for 15+ minutes — preventing the
    'invalid session id' crash that occurs on long multi-company batches.
    """
    results = []
    annual_report_data = {}
    for idx, name in enumerate(company_names):
        driver = build_driver(headless=headless)
        try:
            login_if_configured(driver)
            result, annual_data = _scrape_one(driver, name, fetch_annual_reports, num_annual_report_years)
        except WebDriverException as exc:
            logger.error("Browser crash on company '%s': %s. Retrying with fresh driver.", name, str(exc).split('\n')[0])
            try:
                driver.quit()
            except Exception:
                pass
            driver = build_driver(headless=headless)
            try:
                login_if_configured(driver)
                result, annual_data = _scrape_one(driver, name, fetch_annual_reports, num_annual_report_years)
            except Exception as retry_exc:
                logger.error("Retry also failed for '%s': %s", name, retry_exc)
                from scraper.company import CompanyResult
                result = CompanyResult(query=name, fatal_error=str(retry_exc))
                annual_data = {}
        finally:
            try:
                driver.quit()
            except Exception:
                pass

        results.append(result)
        annual_report_data[name] = annual_data
        if idx < len(company_names) - 1:
            time.sleep(delay_between)
    return results, annual_report_data


def main():
    parser = argparse.ArgumentParser(description="Scrape financial data from Screener.in + annual report PDFs into Excel.")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--company", help="Single company name to search for, e.g. 'Reliance Industries'")
    group.add_argument("--batch", help="Path to a CSV file with one company name per line")
    parser.add_argument("--output", default=None, help="Output .xlsx path (default: auto-generated)")
    parser.add_argument("--headful", action="store_true", help="Show the browser window (disables headless mode)")
    parser.add_argument("--delay", type=float, default=2.5, help="Delay in seconds between companies in batch mode")
    parser.add_argument("--annual-reports", action="store_true", help="Also fetch annual-report PDFs for 'Other Financial Information' fields (slow)")
    args = parser.parse_args()

    if args.company:
        company_names = [args.company]
        default_output = f"{args.company.replace(' ', '_')}_financials.xlsx"
    else:
        batch_path = Path(args.batch)
        if not batch_path.exists():
            logger.error("Batch file not found: %s", batch_path)
            sys.exit(1)
        company_names = read_company_list(batch_path)
        if not company_names:
            logger.error("No company names found in %s", batch_path)
            sys.exit(1)
        default_output = f"{batch_path.stem}_financials.xlsx"

    output_path = args.output or default_output
    headless = not args.headful

    logger.info("Scraping %d compan(y/ies): %s", len(company_names), company_names)
    results, annual_report_data = scrape_companies_with_annual_reports(
        headless, company_names, delay_between=args.delay, fetch_annual_reports=args.annual_reports
    )

    write_template_workbook(results, annual_report_data, output_path)
    logger.info("Wrote results to %s", output_path)

    print("\n=== Run summary ===")
    for r in results:
        status = "FATAL: " + r.fatal_error if r.fatal_error else ", ".join(
            f"{k}={v}" for k, v in r.section_status.items()
        )
        print(f"- {r.query} -> matched '{r.matched_name}' ({r.match_type}) | {status}")

    print(f"\nFile downloaded: {Path(output_path).resolve()}")


if __name__ == "__main__":
    main()
