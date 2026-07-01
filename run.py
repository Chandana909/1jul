"""Single entry point for this project: just run `python run.py`.

No frontend, no required flags. Optionally pass a company name directly:
    python run.py
    python run.py Reliance Industries
"""
import logging
import sys
from pathlib import Path

from main import read_company_list, scrape_companies_with_annual_reports
from scraper.template_excel_writer import write_template_workbook

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("screener_scraper")

DEFAULT_BATCH_FILE = Path(__file__).parent / "companies.csv"


def get_company_names():
    if len(sys.argv) > 1:
        return [" ".join(sys.argv[1:])]

    if DEFAULT_BATCH_FILE.exists():
        choice = input(
            f"Found {DEFAULT_BATCH_FILE.name} - press Enter to scrape that whole list, "
            "or type a single company name: "
        ).strip()
        if choice:
            return [choice]
        names = read_company_list(DEFAULT_BATCH_FILE)
        if names:
            return names

    choice = input("Enter a company name to scrape: ").strip()
    if not choice:
        print("No company name given. Exiting.")
        sys.exit(1)
    return [choice]


def main():
    company_names = get_company_names()
    output_path = (
        "financials.xlsx"
        if len(company_names) > 1
        else f"{company_names[0].replace(' ', '_')}_financials.xlsx"
    )

    logger.info("Scraping %d compan(y/ies): %s", len(company_names), company_names)
    results, annual_report_data = scrape_companies_with_annual_reports(True, company_names, fetch_annual_reports=False)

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
