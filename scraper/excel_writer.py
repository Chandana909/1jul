from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from scraper.mapping import (
    compulsory_balance_sheet,
    compulsory_cash_flow,
    compulsory_profit_loss,
    key_ratios_trend,
    summary_row,
)

TITLE_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
TITLE_FONT = Font(bold=True, color="FFFFFF", size=12)
HEADER_FONT = Font(bold=True)
HEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
LABEL_FONT = Font(bold=True)
NA = "N/A"
NUM_FORMAT = "#,##0.00"


def _autofit(ws, max_width=42):
    widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            length = len(str(cell.value))
            col = cell.column_letter
            widths[col] = min(max(widths.get(col, 8), length + 2), max_width)
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def _write_company_title(ws, row_idx, text):
    cell = ws.cell(row=row_idx, column=1, value=text)
    cell.font = TITLE_FONT
    cell.fill = TITLE_FILL
    return row_idx + 1


def _write_header_row(ws, row_idx, headers):
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    return row_idx + 1


def _write_trend_block(ws, row_idx, periods, field_rows):
    """field_rows: dict[label] -> dict[period] -> value (or None)."""
    row_idx = _write_header_row(ws, row_idx, ["Field"] + periods)
    for label, period_map in field_rows.items():
        ws.cell(row=row_idx, column=1, value=label).font = LABEL_FONT
        for col_idx, period in enumerate(periods, start=2):
            value = period_map.get(period) if period_map else None
            cell = ws.cell(row=row_idx, column=col_idx)
            if value is None:
                cell.value = NA
                cell.alignment = Alignment(horizontal="center")
            else:
                cell.value = value
                cell.number_format = NUM_FORMAT
        row_idx += 1
    return row_idx + 1


def _write_status_note(ws, row_idx, result):
    issues = [f"{k}: {v}" for k, v in result.section_status.items() if v != "ok"]
    if result.fatal_error:
        issues.insert(0, f"FATAL: {result.fatal_error}")
    if issues:
        ws.cell(row=row_idx, column=1, value="Scrape notes: " + "; ".join(issues)).font = Font(
            italic=True, color="C00000"
        )
        row_idx += 1
    return row_idx


def build_summary_sheet(wb, results):
    ws = wb.active
    ws.title = "Summary"
    if not results:
        return

    rows = [summary_row(r) for r in results]
    headers = list(rows[0].keys())
    _write_header_row(ws, 1, headers)

    for r_idx, row in enumerate(rows, start=2):
        for c_idx, key in enumerate(headers, start=1):
            value = row.get(key)
            cell = ws.cell(row=r_idx, column=c_idx)
            if value is None:
                cell.value = NA
            elif isinstance(value, (int, float)):
                cell.value = value
                cell.number_format = NUM_FORMAT
            else:
                cell.value = value

    ws.freeze_panes = "A2"
    _autofit(ws)


def build_balance_sheet_sheet(wb, results):
    ws = wb.create_sheet("Balance Sheet")
    row_idx = 1
    for result in results:
        title = result.matched_name or result.query
        row_idx = _write_company_title(ws, row_idx, f"{title}  ({result.query})")
        row_idx = _write_status_note(ws, row_idx, result)
        if result.fatal_error:
            row_idx += 1
            continue
        bs = compulsory_balance_sheet(result)
        periods = bs["periods"]
        field_rows = {k: v for k, v in bs.items() if k != "periods"}
        row_idx = _write_trend_block(ws, row_idx, periods, field_rows)
    ws.freeze_panes = "A2"
    _autofit(ws)


def build_profit_loss_sheet(wb, results):
    ws = wb.create_sheet("P&L")
    row_idx = 1
    for result in results:
        title = result.matched_name or result.query
        row_idx = _write_company_title(ws, row_idx, f"{title}  ({result.query})")
        row_idx = _write_status_note(ws, row_idx, result)
        if result.fatal_error:
            row_idx += 1
            continue
        pl = compulsory_profit_loss(result)
        periods = pl["periods"]
        field_rows = {k: v for k, v in pl.items() if k != "periods"}
        row_idx = _write_trend_block(ws, row_idx, periods, field_rows)

        quarters = result.quarters
        if quarters.get("rows"):
            ws.cell(row=row_idx, column=1, value="Quarterly Results").font = Font(bold=True, italic=True)
            row_idx += 1
            row_idx = _write_trend_block(ws, row_idx, quarters["periods"], quarters["rows"])
    ws.freeze_panes = "A2"
    _autofit(ws)


def build_cash_flow_sheet(wb, results):
    ws = wb.create_sheet("Cash Flow")
    row_idx = 1
    for result in results:
        title = result.matched_name or result.query
        row_idx = _write_company_title(ws, row_idx, f"{title}  ({result.query})")
        row_idx = _write_status_note(ws, row_idx, result)
        if result.fatal_error:
            row_idx += 1
            continue
        cf = compulsory_cash_flow(result)
        periods = cf["periods"]
        field_rows = {k: v for k, v in cf.items() if k != "periods"}
        row_idx = _write_trend_block(ws, row_idx, periods, field_rows)

        if result.cash_flow.get("rows"):
            ws.cell(row=row_idx, column=1, value="Full Cash Flow Detail (as scraped)").font = Font(
                bold=True, italic=True
            )
            row_idx += 1
            row_idx = _write_trend_block(ws, row_idx, result.cash_flow["periods"], result.cash_flow["rows"])
    ws.freeze_panes = "A2"
    _autofit(ws)


def build_ratios_peers_sheet(wb, results):
    ws = wb.create_sheet("Ratios & Peers")
    row_idx = 1
    for result in results:
        title = result.matched_name or result.query
        row_idx = _write_company_title(ws, row_idx, f"{title}  ({result.query})")
        row_idx = _write_status_note(ws, row_idx, result)
        if result.fatal_error:
            row_idx += 1
            continue

        ratios = key_ratios_trend(result)
        periods = ratios["periods"]
        field_rows = {k: v for k, v in ratios.items() if k != "periods"}
        ws.cell(row=row_idx, column=1, value="Key Ratios").font = Font(bold=True, italic=True)
        row_idx += 1
        row_idx = _write_trend_block(ws, row_idx, periods, field_rows)

        if result.shareholding.get("rows"):
            ws.cell(row=row_idx, column=1, value="Shareholding Pattern (by quarter)").font = Font(
                bold=True, italic=True
            )
            row_idx += 1
            row_idx = _write_trend_block(
                ws, row_idx, result.shareholding["periods"], result.shareholding["rows"]
            )

        if result.pl_growth:
            ws.cell(row=row_idx, column=1, value="Growth Metrics").font = Font(bold=True, italic=True)
            row_idx += 1
            for metric_name, period_map in result.pl_growth.items():
                periods2 = list(period_map.keys())
                row_idx = _write_trend_block(ws, row_idx, periods2, {metric_name: period_map})

        peers = result.peers
        if peers.get("rows"):
            ws.cell(row=row_idx, column=1, value="Peer Comparison").font = Font(bold=True, italic=True)
            row_idx += 1
            headers = peers["headers"]
            row_idx = _write_header_row(ws, row_idx, headers)
            for prow in peers["rows"]:
                for c_idx, h in enumerate(headers, start=1):
                    value = prow.get(h)
                    cell = ws.cell(row=row_idx, column=c_idx)
                    if value is None:
                        cell.value = NA
                    elif isinstance(value, (int, float)):
                        cell.value = value
                        cell.number_format = NUM_FORMAT
                    else:
                        cell.value = value
                row_idx += 1
            row_idx += 1
    ws.freeze_panes = "A2"
    _autofit(ws)


def write_workbook(results, output_path):
    wb = Workbook()
    build_summary_sheet(wb, results)
    build_balance_sheet_sheet(wb, results)
    build_profit_loss_sheet(wb, results)
    build_cash_flow_sheet(wb, results)
    build_ratios_peers_sheet(wb, results)
    wb.save(output_path)
    return output_path
