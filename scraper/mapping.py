"""Maps raw scraped trend tables onto the compulsory/optional field list from the spec.

Screener.in does not expose a labeled "Total Current Assets/Liabilities" subtotal for
most companies, so those two fields are intentionally left as None (rendered "N/A" in
the Excel output) rather than guessed at.
"""


def find_row(trend, *label_candidates):
    rows = trend.get("rows", {}) if trend else {}
    lower_map = {k.lower(): k for k in rows}
    for candidate in label_candidates:
        key = lower_map.get(candidate.lower())
        if key is not None:
            return rows[key]
    return {}


def latest_value(period_map, periods):
    for period in reversed(periods):
        if period in period_map and period_map[period] is not None:
            return period_map[period]
    return None


def compulsory_balance_sheet(result):
    bs = result.balance_sheet
    periods = bs.get("periods", [])

    total_assets = find_row(bs, "Total Assets")
    total_liabilities = find_row(bs, "Total Liabilities")
    equity_capital = find_row(bs, "Equity Capital")
    reserves = find_row(bs, "Reserves")
    borrowings = find_row(bs, "Borrowings")
    cash = find_row(bs, "Cash Equivalents", "Cash & Bank")
    trade_receivables = find_row(bs, "Trade receivables", "Trade Receivables")
    current_assets = find_row(bs, "Total Current Assets")
    current_liabilities = find_row(bs, "Total Current Liabilities")

    debt_equity = {}
    for p in periods:
        b = borrowings.get(p)
        eq = (equity_capital.get(p) or 0) + (reserves.get(p) or 0)
        debt_equity[p] = round(b / eq, 3) if b is not None and eq else None

    return {
        "periods": periods,
        "Total Assets": total_assets,
        "Total Liabilities": total_liabilities,
        "Equity Share Capital": equity_capital,
        "Other Equity/Reserves": reserves,
        "Total Debt/Borrowings": borrowings,
        "Cash & Cash Equivalents": cash,
        "Trade Receivables": trade_receivables,
        "Total Current Assets": current_assets,
        "Total Current Liabilities": current_liabilities,
        "Debt/Equity (computed)": debt_equity,
    }


def compulsory_profit_loss(result):
    pl = result.profit_loss
    periods = pl.get("periods", [])
    operating_profit = find_row(pl, "Operating Profit")
    return {
        "periods": periods,
        "Revenue/Sales": find_row(pl, "Sales"),
        "Net Profit": find_row(pl, "Net Profit"),
        "EBITDA (= Operating Profit)": operating_profit,
        "Operating Profit": operating_profit,
        "Total Expenses": find_row(pl, "Expenses"),
    }


def compulsory_cash_flow(result):
    cf = result.cash_flow
    periods = cf.get("periods", [])
    return {
        "periods": periods,
        "Cash from Operating Activities": find_row(cf, "Cash from Operating Activity"),
        "Cash from Investing Activities": find_row(cf, "Cash from Investing Activity"),
        "Cash from Financing Activities": find_row(cf, "Cash from Financing Activity"),
    }


def key_ratios_trend(result):
    pl = result.profit_loss
    ratios = result.ratios
    sh = result.shareholding
    bs_fields = compulsory_balance_sheet(result)

    periods = pl.get("periods") or ratios.get("periods") or []
    opm = find_row(pl, "OPM %")
    roce = find_row(ratios, "ROCE %")
    promoter = find_row(sh, "Promoters")

    return {
        "periods": periods,
        "OPM %": opm,
        "ROCE %": roce,
        "Debt/Equity (computed)": bs_fields["Debt/Equity (computed)"],
        "Promoter Holding % (by quarter, see Shareholding)": promoter,
    }


def summary_row(result):
    bs = compulsory_balance_sheet(result)
    pl = compulsory_profit_loss(result)
    cf = compulsory_cash_flow(result)

    bs_periods = bs["periods"]
    pl_periods = pl["periods"]
    cf_periods = cf["periods"]

    row = {
        "Input Query": result.query,
        "Matched Company": result.matched_name,
        "Match Type": result.match_type,
        "URL": result.url,
        "BSE Code": result.info.get("bse_code"),
        "NSE Symbol": result.info.get("nse_symbol"),
        "Market Cap (Cr.)": result.info.get("market_cap_cr"),
        "Current Price": result.info.get("current_price"),
        "Stock P/E": result.info.get("stock_pe"),
        "Book Value": result.info.get("book_value"),
        "Dividend Yield %": result.info.get("dividend_yield_pct"),
        "ROCE % (latest)": result.info.get("roce_pct"),
        "ROE % (latest)": result.info.get("roe_pct"),
        "Latest Year": bs_periods[-1] if bs_periods else None,
    }
    for label in [
        "Total Assets", "Total Liabilities", "Equity Share Capital", "Other Equity/Reserves",
        "Total Debt/Borrowings", "Cash & Cash Equivalents", "Trade Receivables",
        "Total Current Assets", "Total Current Liabilities",
    ]:
        row[label] = latest_value(bs[label], bs_periods)

    for label in ["Revenue/Sales", "Net Profit", "EBITDA (= Operating Profit)", "Operating Profit", "Total Expenses"]:
        row[label] = latest_value(pl[label], pl_periods)

    for label in ["Cash from Operating Activities", "Cash from Investing Activities", "Cash from Financing Activities"]:
        row[label] = latest_value(cf[label], cf_periods)

    return row
