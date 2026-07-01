import logging

from scraper import notes_parser as np
from scraper.annual_report import get_recent_annual_reports
from scraper.pdf_extract import extract_pages_text

logger = logging.getLogger("screener_scraper")

# (note search keywords, candidate line-label aliases) for fields that live as
# a single labeled row inside a standard notes breakup table.
BREAKUP_FIELD_SPECS = {
    "advance_from_customers": (
        ["other current liabilities", "advance from customer"],
        ["Advance from Customers", "Advances from Customers", "Advance from Customer"],
    ),
    "power_fuel_expense": (
        ["other expenses"],
        ["Power and Fuel", "Power & Fuel", "Electricity Expenses", "Power, Fuel"],
    ),
    "significant_impairment_writeoffs": (
        ["impairment", "written off", "write-off"],
        ["Impairment of Assets", "Impairment Loss", "Assets Written Off", "Write-off of Assets"],
    ),
    "one_time_revenue": (
        ["exceptional item", "other income"],
        ["One-time Revenue", "Profit on Revaluation", "Exceptional Income"],
    ),
    "provision_doubtful_debts": (
        ["other expenses"],
        ["Provision for Doubtful Debts", "Provision for Doubtful Trade Receivables", "Provision for Bad and Doubtful Debts"],
    ),
    "bad_debts_expense": (
        ["other expenses"],
        ["Bad Debts Written Off", "Bad Debts", "Bad debts/advances written off"],
    ),
    "current_maturities_borrowings": (
        ["other current liabilities", "other financial liabilities"],
        ["Current Maturities of Long-term Debt", "Current Maturities of Borrowings", "Current maturities"],
    ),
}

# Related-Party template fields: flagged for manual review only, never auto-summed.
RP_FIELDS = [
    "rp_investments",
    "rp_expenses",
    "rp_revenues",
    "rp_loans_advances",
    "rp_bad_debts",
    "rp_loan_liability",
]


def extract_year_data(pages_text):
    """Run all extractors against one year's annual report pages_text.
    Returns dict: field_name -> (value_or_None, source_note). Never raises -
    any single extractor's failure degrades that field to N/A, not a crash.
    """
    data = {}

    for field, (keywords, aliases) in BREAKUP_FIELD_SPECS.items():
        try:
            data[field] = np.parse_breakup_line(pages_text, keywords, aliases)
        except Exception as exc:
            data[field] = (None, f"N/A - extraction error: {exc}")

    try:
        data["contingent_liabilities"] = np.parse_contingent_liabilities(pages_text)
    except Exception as exc:
        data["contingent_liabilities"] = (None, f"N/A - extraction error: {exc}")

    try:
        data["auditor_remuneration"] = np.parse_auditor_remuneration(pages_text)
    except Exception as exc:
        data["auditor_remuneration"] = (None, f"N/A - extraction error: {exc}")

    try:
        ageing = np.parse_ageing_schedule(pages_text)
        data["debtors_over_1yr"] = ageing["debtors_over_1yr"]
        data["creditors_over_1yr"] = ageing["creditors_over_1yr"]
        data["disputed_trade_receivable"] = ageing["disputed_trade_receivable"]
    except Exception as exc:
        reason = (None, f"N/A - extraction error: {exc}")
        data["debtors_over_1yr"] = reason
        data["creditors_over_1yr"] = reason
        data["disputed_trade_receivable"] = reason

    try:
        note_num, page_num, basis = np.locate_related_party_note(pages_text)
        if page_num:
            ref = f"N/A - see Note {note_num or '?'}, p.{page_num} ({basis or 'Annual Report'}) - manual review (not auto-summed, see plan)"
        else:
            ref = "N/A - Related Party Disclosures note not found"
    except Exception as exc:
        ref = f"N/A - extraction error: {exc}"
    for rp_field in RP_FIELDS:
        data[rp_field] = (None, ref)

    return data


def get_annual_report_data(driver, symbol, num_years=4):
    """Returns dict: fiscal_year -> {field_name: (value, source_note)}.
    Never raises - a failure for a given year is logged and that year is skipped,
    so one bad PDF never aborts scraping for the rest of the company/batch.
    """
    results = {}
    for fiscal_year, pdf_path in get_recent_annual_reports(driver, symbol, num_years=num_years):
        try:
            pages_text = extract_pages_text(pdf_path)
            results[fiscal_year] = extract_year_data(pages_text)
            logger.info("Extracted annual-report notes for %s FY%s (%d pages)", symbol, fiscal_year, len(pages_text))
        except Exception as exc:
            logger.warning("Failed to extract annual-report notes for %s FY%s: %s", symbol, fiscal_year, exc)
    return results
