"""Excel writer that matches the user's Schedule III template exactly.

All data comes from Screener.in (no PDFs). Calculated fields use the
percentage rows that appear in Screener's logged-in P&L expansion.
Fields that cannot be sourced or computed from Screener are collected
in a 'Not Available on Screener.in' note block at the bottom of each sheet.
"""
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill

from scraper.mapping import find_row

NA = "N/A"
NUM_FORMAT = "#,##0.00"
PCT_FORMAT = "0.00%"

TITLE_FILL   = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
TITLE_FONT   = Font(bold=True, color="FFFFFF", size=12)
HEADER_FONT  = Font(bold=True)
HEADER_FILL  = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
CAT_FONT     = Font(bold=True, italic=True)
NOTE_FONT    = Font(italic=True, color="808080")
NA_FONT      = Font(color="999999")
NOTE_FILL    = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")
COMMENT_AUTH = "screener_scraper"


# ---------------------------------------------------------------------------
# Helper: parse a percentage string like "24%" → 0.24
# ---------------------------------------------------------------------------
def _pct(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return val / 100.0
    try:
        return float(str(val).replace("%", "").strip()) / 100.0
    except ValueError:
        return None


def _row(company, trend_attr, *aliases):
    return find_row(getattr(company, trend_attr), *aliases)


def _v(period_map, period):
    """Get the value for a period, returning None if absent."""
    return period_map.get(period)


def _calc(fn, company, period):
    try:
        return fn(company, period)
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Resolver factories
# ---------------------------------------------------------------------------
def _s(trend_attr, *aliases):
    """Direct Screener value."""
    def r(co, _, p):
        return _v(_row(co, trend_attr, *aliases), p), None
    return r


def _c(fn, note=None):
    """Computed from Screener values."""
    def r(co, _, p):
        try:
            return fn(co, p), note
        except Exception:
            return None, note
    return r


def _na(reason):
    def r(co, _, p):
        return None, reason
    return r


# ---------------------------------------------------------------------------
# Balance Sheet resolvers
# ---------------------------------------------------------------------------
def _ppe(co, p):
    fa  = _v(_row(co, "balance_sheet", "Fixed Assets"), p)
    ia  = _v(_row(co, "balance_sheet", "Intangible Assets"), p)
    if fa is None: return None
    return fa - (ia or 0)


def _noncurrent_borrowings(co, p):
    total = _v(_row(co, "balance_sheet", "Borrowings"), p)
    st    = _v(_row(co, "balance_sheet", "Short term Borrowings"), p)
    if total is None: return None
    return total - (st or 0)


def _total_equity(co, p):
    cap = _v(_row(co, "balance_sheet", "Equity Capital"), p)
    res = _v(_row(co, "balance_sheet", "Reserves"), p)
    if cap is None or res is None: return None
    return cap + res


# ---------------------------------------------------------------------------
# P&L resolvers
# ---------------------------------------------------------------------------
def _emp_cost(co, p):
    sales = _v(_row(co, "profit_loss", "Sales"), p)
    pct   = _pct(_v(_row(co, "profit_loss", "Employee Cost %"), p))
    if sales is None or pct is None: return None
    return sales * pct


def _other_exp(co, p):
    sales = _v(_row(co, "profit_loss", "Sales"), p)
    mfg   = _pct(_v(_row(co, "profit_loss", "Manufacturing Cost %"), p))
    oth   = _pct(_v(_row(co, "profit_loss", "Other Cost %"), p))
    if sales is None: return None
    return sales * ((mfg or 0) + (oth or 0))


def _current_tax(co, p):
    pbt  = _v(_row(co, "profit_loss", "Profit before tax"), p)
    pct  = _pct(_v(_row(co, "profit_loss", "Tax %"), p))
    if pbt is None or pct is None: return None
    return pbt * pct


def _change_in_inventory(co, p):
    """Opening inventory - Closing inventory = prior-year BS - current-year BS."""
    periods = co.balance_sheet.get("periods", [])
    inv_row = _row(co, "balance_sheet", "Inventories")
    if not inv_row or p not in periods:
        return None
    idx = periods.index(p)
    if idx == 0:
        return None
    prior_p = periods[idx - 1]
    opening = inv_row.get(prior_p)
    closing = inv_row.get(p)
    if opening is None or closing is None:
        return None
    return opening - closing


def _total_income(co, p):
    sales = _v(_row(co, "profit_loss", "Sales"), p)
    oth   = _v(_row(co, "profit_loss", "Other income normal"), p)
    if sales is None: return None
    return sales + (oth or 0)


NOT_ON_SCREENER = "Not available on Screener.in"

# ---------------------------------------------------------------------------
# Row specs: (label, resolver, is_category_header)
# resolver = None  means skip (spacer/category row has no data cells)
# ---------------------------------------------------------------------------
BALANCE_SHEET_ROWS = [
    ("ASSETS", None, True),
    ("Non-current assets", None, True),
    ("(a) Property, Plant and Equipment", _c(_ppe, "Computed: Fixed Assets − Intangible Assets"), False),
    ("(b) Capital work-in-progress",       _s("balance_sheet", "CWIP"), False),
    ("(c) Investment Property",            _na(NOT_ON_SCREENER), False),
    ("(d) Goodwill",                        _na(NOT_ON_SCREENER), False),
    ("(e) Other Intangible assets",         _s("balance_sheet", "Intangible Assets"), False),
    ("(f) Intangible assets under development", _na(NOT_ON_SCREENER), False),
    ("(g) Biological Assets other than bearer plants", _na(NOT_ON_SCREENER), False),
    ("(h) Financial Assets", None, True),
    ("  (i) Investments",                   _s("balance_sheet", "Investments"), False),
    ("  (ii) Trade receivables",            _na(NOT_ON_SCREENER), False),
    ("  (iii) Loans",                       _na(NOT_ON_SCREENER), False),
    ("  (iv) Others",                       _na(NOT_ON_SCREENER), False),
    ("(i) Deferred tax assets (net)",       _na(NOT_ON_SCREENER), False),
    ("(j) Other non-current assets",        _na(NOT_ON_SCREENER), False),
    ("Total Non Current Assets",            _na(NOT_ON_SCREENER), False),
    ("Total Fixed assets",                  _s("balance_sheet", "Fixed Assets"), False),
    ("", None, False),
    ("Current assets", None, True),
    ("(a) Inventories",                     _s("balance_sheet", "Inventories"), False),
    ("(b) Financial Assets", None, True),
    ("  (i) Investments",                   _na(NOT_ON_SCREENER), False),
    ("  (ii) Trade receivables",            _s("balance_sheet", "Trade receivables"), False),
    ("  (iii) Cash and cash equivalents",   _s("balance_sheet", "Cash Equivalents"), False),
    ("  (iv) Bank balances other than (iii) above", _na(NOT_ON_SCREENER), False),
    ("  (v) Loans",                         _s("balance_sheet", "Loans n Advances"), False),
    ("  (vi) Others",                       _na(NOT_ON_SCREENER), False),
    ("(c) Current Tax Assets (Net)",        _na(NOT_ON_SCREENER), False),
    ("(d) Other current assets",            _s("balance_sheet", "Other asset items"), False),
    ("Total Current Assets",                _na(NOT_ON_SCREENER), False),
    ("Total Assets",                        _s("balance_sheet", "Total Assets"), False),
    ("", None, False),
    ("EQUITY", None, True),
    ("Equity Share Capital",                _s("balance_sheet", "Equity Capital"), False),
    ("Other Equity",                        _s("balance_sheet", "Reserves"), False),
    ("Total Equity",                        _c(_total_equity, "Computed: Equity Capital + Reserves"), False),
    ("Profit for the year",                 _s("profit_loss", "Net Profit"), False),
    ("Change in FCTR",                      _na(NOT_ON_SCREENER), False),
    ("NCI share of loss",                   _s("balance_sheet", "Non controlling int"), False),
    ("", None, False),
    ("LIABILITIES", None, True),
    ("Non-current liabilities", None, True),
    ("(a) Financial Liabilities", None, True),
    ("  (i) Borrowings",                    _c(_noncurrent_borrowings, "Computed: Total Borrowings − Short term Borrowings"), False),
    ("  (ii) Trade Payables",               _na(NOT_ON_SCREENER), False),
    ("  (iii) Other financial liabilities", _na(NOT_ON_SCREENER), False),
    ("(b) Provisions",                      _na(NOT_ON_SCREENER), False),
    ("(c) Deferred tax liabilities (Net)",  _na(NOT_ON_SCREENER), False),
    ("(d) Other non-current liabilities",   _na(NOT_ON_SCREENER), False),
    ("Total Non-current Liabilities",       _na(NOT_ON_SCREENER), False),
    ("", None, False),
    ("Current liabilities", None, True),
    ("(a) Financial Liabilities", None, True),
    ("  (i) Borrowings",                    _s("balance_sheet", "Short term Borrowings"), False),
    ("  (ii) Trade payables",               _s("balance_sheet", "Trade Payables"), False),
    ("  (iii) Other financial liabilities", _na(NOT_ON_SCREENER), False),
    ("(b) Other current liabilities",       _s("balance_sheet", "Other liability items"), False),
    ("(c) Provisions",                      _na(NOT_ON_SCREENER), False),
    ("(d) Current Tax Liabilities (Net)",   _na(NOT_ON_SCREENER), False),
    ("Total Current Liabilities",           _na(NOT_ON_SCREENER), False),
    ("Total Liabilities",                   _s("balance_sheet", "Total Liabilities"), False),
    ("Total Equity and Liabilities",        _s("balance_sheet", "Total Liabilities"), False),
    ("Total debt",                          _s("balance_sheet", "Borrowings"), False),
]

PROFIT_LOSS_ROWS = [
    ("INCOME", None, True),
    ("I. Revenue from operations",          _s("profit_loss", "Sales"), False),
    ("II. Other income",                    _s("profit_loss", "Other income normal"), False),
    ("III. Total Income (I + II)",          _c(_total_income, "Computed: Sales + Other income normal"), False),
    ("", None, False),
    ("EXPENSES", None, True),
    ("Cost of materials consumed",          _s("profit_loss", "Raw material cost", "Raw Material Cost"), False),
    ("Purchases of Stock-in-Trade",         _na(NOT_ON_SCREENER), False),
    ("Changes in inventories",              _s("profit_loss", "Change in inventory"), False),
    ("Employee benefits expense",           _c(_emp_cost, "Computed: Sales × Employee Cost % (Screener)"), False),
    ("Finance costs",                       _s("profit_loss", "Interest"), False),
    ("Depreciation and amortisation expense", _s("profit_loss", "Depreciation"), False),
    ("Other expenses",                      _c(_other_exp, "Computed: Sales × (Manufacturing Cost % + Other Cost %)"), False),
    ("Total expenses",                      _s("profit_loss", "Expenses"), False),
    ("V. Profit before exceptional items and tax", _s("profit_loss", "Profit before tax"), False),
    ("VI. Exceptional items",               _s("profit_loss", "Exceptional items", "Exceptional items AT"), False),
    ("VII. Profit/(loss) before tax",       _s("profit_loss", "Profit before tax"), False),
    ("", None, False),
    ("TAXES", None, True),
    ("(1) Current tax",                     _c(_current_tax, "Computed: Profit before tax × Tax %"), False),
    ("(2) Deferred tax",                    _na(NOT_ON_SCREENER), False),
    ("VIII. Tax expense",                   _c(_current_tax, "Computed: Profit before tax × Tax %"), False),
    ("", None, False),
    ("PROFIT / LOSS", None, True),
    ("IX. Profit for the period from continuing operations", _s("profit_loss", "Net Profit"), False),
    ("X. Profit/(loss) from discontinued operations",       _na(NOT_ON_SCREENER), False),
    ("XI. Tax expense of discontinued operations",          _na(NOT_ON_SCREENER), False),
    ("XII. Profit from Discontinuing operations (after tax)", _na(NOT_ON_SCREENER), False),
    ("XIII. Profit/(Loss) after taxes",     _s("profit_loss", "Net Profit"), False),
    ("", None, False),
    ("EBITDA",                              _na("Computed on Ratios sheet"), False),
    ("EBIT",                                _na("Computed on Ratios sheet"), False),
]

CASH_FLOW_ROWS = [
    ("Cash Flows From Operations",          _s("cash_flow", "Cash from Operating Activity"), False),
    ("Cash Flows From Investing",           _s("cash_flow", "Cash from Investing Activity"), False),
    ("Cash Flows From Financing",           _s("cash_flow", "Cash from Financing Activity"), False),
]

# Fields not available from Screener - shown as a note block
BS_NOT_AVAILABLE = [
    "(c) Investment Property",
    "(d) Goodwill (split from Intangibles)",
    "(f) Intangible assets under development",
    "(g) Biological Assets",
    "(h)(ii) Trade receivables (non-current split)",
    "(h)(iii) Loans (non-current split)",
    "(h)(iv) Other Financial Assets (non-current)",
    "(b)(i) Current Investments",
    "(b)(iv) Bank balances other than cash",
    "(b)(vi) Other Financial Assets (current)",
    "(c) Current Tax Assets (Net)",
    "Total Current Assets / Total Non-current Assets / Total Non-current Liabilities / Total Current Liabilities",
    "(a)(ii) Trade Payables (non-current)",
    "(a)(iii) Other financial liabilities (non-current + current)",
    "(b) Provisions (non-current + current)",
    "(c) Deferred tax liabilities (Net)",
    "(d) Other non-current liabilities",
    "(d) Current Tax Liabilities (Net)",
]

PL_NOT_AVAILABLE = [
    "Purchases of Stock-in-Trade (cannot be split from Material Cost %)",
    "(2) Deferred tax (only combined Tax % available)",
    "Discontinued operations (X, XI, XII)",
]

CF_NOT_AVAILABLE = [
    "Contingent Liabilities",
    "Creditors / Debtors outstanding for more than 1 year (requires Annual Report PDF - removed per user request)",
    "Advance from Customers (requires Annual Report PDF)",
    "Power and fuel/electricity Expenses (requires Annual Report PDF)",
    "Auditors Remunerations (requires Annual Report PDF)",
    "Related Party transactions (requires Annual Report PDF - flagged for manual review)",
    "All other 'Other Financial Information' fields",
]


# ---------------------------------------------------------------------------
# Writer helpers
# ---------------------------------------------------------------------------
def _autofit(ws, max_w=50):
    widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None: continue
            col = cell.column_letter
            widths[col] = min(max(widths.get(col, 8), len(str(cell.value)) + 2), max_w)
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def _write_company_title(ws, row_idx, text):
    cell = ws.cell(row=row_idx, column=1, value=text)
    cell.font = TITLE_FONT
    cell.fill = TITLE_FILL
    return row_idx + 1


def _write_header_row(ws, row_idx, periods):
    ws.cell(row=row_idx, column=1, value="Particulars").font = HEADER_FONT
    ws.cell(row=row_idx, column=1).fill = HEADER_FILL
    for col, p in enumerate(periods, start=2):
        cell = ws.cell(row=row_idx, column=col, value=p)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    return row_idx + 1


def _write_not_available_block(ws, row_idx, title, items):
    if not items:
        return row_idx
    row_idx += 1
    ws.cell(row=row_idx, column=1, value=f"── {title} ──").font = Font(bold=True, color="808080")
    row_idx += 1
    for item in items:
        cell = ws.cell(row=row_idx, column=1, value=f"• {item}")
        cell.font = NOTE_FONT
        row_idx += 1
    return row_idx + 1


def _write_sheet(ws, results, row_specs, not_available_items, not_available_title):
    row_idx = 1
    for result in results:
        title = result.matched_name or result.query
        row_idx = _write_company_title(ws, row_idx, f"{title}  ({result.query})")

        periods = (result.balance_sheet.get("periods")
                   or result.profit_loss.get("periods")
                   or result.cash_flow.get("periods") or [])

        row_idx = _write_header_row(ws, row_idx, periods)

        # Collect labels that have no data — they go to the note block.
        auto_missing = []

        # Track the last category row written so we can remove it if no data
        # rows follow (avoids orphaned category headers).
        last_cat_row_idx = None
        rows_written_under_cat = 0

        for label, resolver, is_cat in row_specs:
            if resolver is None:
                # Category header or blank spacer
                if label == "":
                    row_idx += 1
                else:
                    # Save position; we'll erase it later if nothing under it
                    last_cat_row_idx = row_idx
                    rows_written_under_cat = 0
                    ws.cell(row=row_idx, column=1, value=label).font = CAT_FONT
                    row_idx += 1
                continue

            # Evaluate all periods to decide whether this row has any real data
            resolved = [(resolver(result, {}, p)) for p in periods]
            has_data = any(v is not None for v, _ in resolved)

            if not has_data:
                # Nothing to show — move to the note block
                if label and label.strip():
                    auto_missing.append(label)
                continue

            # At least one real value — write the row
            rows_written_under_cat += 1
            ws.cell(row=row_idx, column=1, value=label)
            for col, (period, (value, note)) in enumerate(zip(periods, resolved), start=2):
                cell = ws.cell(row=row_idx, column=col)
                cell.value = value
                cell.number_format = NUM_FORMAT
                if note:
                    cell.comment = Comment(note, COMMENT_AUTH)
            row_idx += 1

        # Remove the last category header if nothing was written under it
        if last_cat_row_idx is not None and rows_written_under_cat == 0:
            ws.cell(row=last_cat_row_idx, column=1, value=None)

        # Combine hardcoded + auto-detected missing fields
        all_missing = list(not_available_items) + auto_missing
        row_idx = _write_not_available_block(ws, row_idx, not_available_title, all_missing)

    ws.freeze_panes = "B2"
    _autofit(ws)


def write_template_workbook(results, annual_report_data, output_path):
    wb = Workbook()

    ws_bs = wb.active
    ws_bs.title = "Balance Sheet"
    _write_sheet(ws_bs, results, BALANCE_SHEET_ROWS, BS_NOT_AVAILABLE,
                 "Fields not available on Screener.in (require Annual Report PDF or statutory filings)")

    ws_pl = wb.create_sheet("P&L")
    _write_sheet(ws_pl, results, PROFIT_LOSS_ROWS, PL_NOT_AVAILABLE,
                 "Fields not available on Screener.in")

    ws_cf = wb.create_sheet("Cash Flow")
    _write_sheet(ws_cf, results, CASH_FLOW_ROWS, CF_NOT_AVAILABLE,
                 "Other Financial Information fields (removed per user request — require Annual Report PDF)")

    wb.save(output_path)
    return output_path
