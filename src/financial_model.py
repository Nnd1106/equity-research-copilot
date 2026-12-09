"""Builds a real, linked 3-statement financial model + DCF + comps +
sensitivity + dashboard workbook, entirely with deterministic openpyxl
formula-writing -- no AI model of any kind is involved in building this
workbook; everything here is standard spreadsheet construction code. The
only "intelligence" anywhere near this feature is the free, local,
open-source models already used elsewhere in the project (Table
Transformer, via model_data.py, to get the historical anchors below) --
never a call to Claude or any other paid LLM API, at build time or at run
time.

Historical actuals come from `model_data.extract_financials()` -- a
handful of reliably-extracted anchors (Revenue, Total income, PBT, Tax,
PAT, PP&E, Equity, Debt, Cash, Receivables, Inventories, Payables), never
a fabricated number. Everything the model needs beyond those anchors
(EBITDA, EBIT) is reconstructed via real accounting identities
(EBITDA = PBT + Interest + D&A) rather than invented. Every projected-year
cell is a genuine formula referencing the Assumptions tab and/or other
statement tabs -- not a static number typed in.

Color convention (see model_styles.py for the full rationale): blue =
hardcoded input (including historical anchors, which are inputs pulled
from the PDF, not formulas), black = same-sheet formula, green = formula
referencing another sheet in this workbook, dark red = balance-check /
validation row.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference, Series
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.data_source import NumDataSource, NumRef
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula

from . import model_styles as S

N_PROJ = 5  # Y1E..Y5E -- always 5, regardless of how many historical years were found


def _col(i: int) -> str:
    return get_column_letter(i)


def _compute_cols(n_hist: int, n_proj: int = N_PROJ) -> tuple[list[str], list[str], list[str]]:
    """Historical columns start at C; however many of them there are (as
    few as 1, from a single filing, up to 6, from 3 merged annual reports
    -- see historical.py), the N_PROJ projected columns always start
    immediately after the last one, so every other tab's cross-sheet
    references to 'the first projected column' stay correct without
    knowing the historical count themselves."""
    n_hist = max(n_hist, 1)
    hist_cols = [get_column_letter(3 + i) for i in range(n_hist)]
    proj_cols = [get_column_letter(3 + n_hist + i) for i in range(n_proj)]
    return hist_cols, proj_cols, hist_cols + proj_cols


# Row maps for the three statements -- shared across this module (DCF/Comps
# reference them when pulling EBITDA, cash, debt, etc.) so a row never shifts
# in one place without shifting everywhere it's referenced.
IS_ROWS = {"revenue": 6, "growth_memo": 7, "margin_memo": 8, "ebitda": 9, "da": 10,
           "ebit": 11, "interest": 12, "pbt": 13, "tax": 14, "pat": 15,
           "dividends": 16, "re_addition": 17}
BS_ROWS = {"ppe": 6, "cash": 7, "trade_receivables": 8, "inventories": 9,
           "other_assets_plug": 10, "total_assets": 11,
           "equity_share_capital": 13, "other_equity": 14, "total_equity": 15,
           "borrowings": 17, "trade_payables": 18, "total_liabilities": 19,
           "total_equity_and_liabilities": 21, "balance_check": 22}
CF_ROWS = {"pat": 6, "da": 7, "delta_recv": 8, "delta_payables": 9, "delta_inventory": 10,
           "cfo": 11, "capex": 13, "cfi": 14, "dividends_paid": 16, "debt_raised": 17,
           "cff": 18, "net_change_cash": 20, "opening_cash": 21, "closing_cash": 22}


@dataclass
class ModelInputs:
    company_name: str
    latest_fy: int  # e.g. 2026 -> most recent historical column is FY2026A
    financials: dict  # single-report (current, prior) pairs, from model_data.extract_financials() -- still
                       # used for the Assumptions tab's default-driver math, which only ever needs the latest 2 years
    shares_outstanding_cr: float | None = None   # crore of shares
    current_price: float | None = None            # Rs
    peer_comps: list = field(default_factory=list)  # [{"name","pe","roe","roce","eps","ev_ebitda"}]
    sentiment_tone: str | None = None
    margin_pressure_flagged: bool = False  # from red-flag/sentiment scan -> nudge EBITDA margin default down
    hist_years: list = field(default_factory=list)       # sorted ascending, e.g. [2021,2022,2023,2024,2025,2026]
    financials_series: dict = field(default_factory=dict)  # {"Profit and Loss"|"Balance Sheet": {key: {year: value}}} -- from historical.py
    quarterly: dict | None = None  # {"dates":[...], "sales":[...], "net_profit":[...]} from fetch.fetch_quarterly_results(), or None if unavailable
    hist_cols: list = field(default_factory=list)   # set once in build_financial_model(), e.g. ["C","D","E","F","G","H"]
    proj_cols: list = field(default_factory=list)   # e.g. ["I","J","K","L","M"]
    all_cols: list = field(default_factory=list)
    report_sources: list = field(default_factory=list)  # [{"label","url"}], from historical.fetch_historical_series() -- for the Home tab's Sources section
    screener_url: str | None = None  # screener.in slug, e.g. "/company/TATAMOTORS/consolidated/" -- also a Sources entry
    price_series: object = None  # market_data.PriceSeries | None -- daily NSE closes, for the Risk Analysis tab


def hv(financials: dict, statement: str, key: str, which: str) -> float | None:
    pair = financials.get(statement, {}).get(key)
    if pair is None:
        return None
    return pair[0] if which == "cur" else pair[1]


# Generic "verify against source" threshold for a historical line item's
# year-on-year swing -- not tuned to any one company or line item. Applies
# uniformly across every extracted Income Statement / Balance Sheet figure.
HIST_JUMP_THRESHOLD = 0.6


def _write_hist_input(ws, row, col_letter, value, prev_value=None, prev_year=None, cur_year=None, note_col=None):
    cell = ws[f"{col_letter}{row}"]
    if value is None:
        cell.value = 0
        cell.font = S.input_font()
        cell.fill = S.PLACEHOLDER_FILL
        cell.number_format = S.ACCOUNTING_FMT
        return cell
    cell.value = value
    cell.font = S.input_font()
    cell.number_format = S.ACCOUNTING_FMT
    if prev_value not in (None, 0) and prev_year is not None and cur_year is not None:
        pct = (value - prev_value) / abs(prev_value)
        if abs(pct) >= HIST_JUMP_THRESHOLD:
            S.flag_large_change(cell, pct, prev_value, value, prev_year, cur_year)
    return cell


def _year_headers(ws, row, m: "ModelInputs", start_col="C"):
    n_proj = len(m.proj_cols)
    years = list(m.hist_years) + [m.hist_years[-1] + i for i in range(1, n_proj + 1)]
    suffixes = ["A"] * len(m.hist_years) + ["E"] * n_proj
    start_idx = openpyxl.utils.column_index_from_string(start_col)
    for i, (yr, suf) in enumerate(zip(years, suffixes)):
        c = ws.cell(row=row, column=start_idx + i, value=f"FY{yr}{suf}")
        c.font = openpyxl.styles.Font(bold=True)
        c.alignment = openpyxl.styles.Alignment(horizontal="center")


# ---------------------------------------------------------------- Home
#
# A cover/landing tab, structure modeled on the author's own
# github.com/Nnd1106/anup-engineering-model workbook's "Cover Page" sheet
# (its own name, author, table-of-contents, color key and disclaimer
# sections) -- adapted here as "Home" with one real addition that model's
# own Cover Page doesn't have: its table-of-contents entries are plain
# text, not internal hyperlinks. Every entry below is a genuine Excel
# internal hyperlink (clicking it jumps straight to that sheet), since a
# model this many tabs deep benefits from a clickable index more than a
# printed one does.

HOME_TOC = [
    ("Assumptions", "Every driver the projected years run on -- growth, margins, WACC, terminal value -- in one place to change."),
    ("Income Statement", "Revenue through PAT, historicals (extracted from the filing) plus 5 years of formula-driven projections."),
    ("Balance Sheet", "Simplified operating balance sheet (the lines that drive the cash-flow cycle) with a balance check."),
    ("Cash Flow", "Operating/investing/financing cash flow, linked from the Income Statement and Balance Sheet."),
    ("DCF", "Unlevered free cash flow, terminal value (Gordon Growth and Exit Multiple), and implied value per share."),
    ("Comps", "Peer trading multiples (P/E, ROE, ROCE, EV/EBITDA) and the implied valuation range from them."),
    ("Sensitivity", "Live WACC x terminal-growth and WACC x exit-multiple grids, color-scaled by implied value."),
    ("Monte Carlo", "1,000 live random DCF trials (Press F9 to re-run) -- a distribution, not a single point estimate, for the implied value per share."),
    ("Graphical Representation", "Revenue, profitability, PAT/EPS and return-ratio trends, valuation football field, EV/EBITDA vs. margin, DCF scenarios and peer comps, all in one view."),
    ("Risk Analysis", "Historical daily-return volatility, Value-at-Risk and Expected Shortfall, from the stock's own free Yahoo Finance price history."),
]


def _build_home(wb, m: ModelInputs, sheet_order: list[str]):
    ws = wb.create_sheet("Home")
    for c, w in zip("ABCDEFGH", [2, 46, 4, 4, 4, 4, 4, 4]):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- Financial Model & Equity Valuation", 1, 6)
    ws.cell(row=2, column=2,
            value="Integrated 3-statement model, DCF, peer comps, sensitivity, Monte Carlo simulation and a "
                  "valuation dashboard -- built entirely by an automated, deterministic data-extraction and "
                  "spreadsheet-construction pipeline. No AI/LLM is used to build or populate this workbook.").font = S.placeholder_note_font()

    row = 4
    S.style_section(ws, "ABOUT THIS MODEL", row, 2, 6)
    row += 1
    about = (
        f"{m.company_name} is an NSE/BSE-listed Indian company. Historical financial-statement figures on the "
        f"Income Statement and Balance Sheet tabs are extracted directly from {m.company_name}'s own annual "
        f"report filings, using Microsoft's free, open-weight Table Transformer (object detection on the PDF's "
        f"table grids, read against its own text layer) -- not OCR, and not any AI/LLM, at build time or run "
        f"time. Trading multiples, peer data and quarterly results come from screener.in; the current price and "
        f"the Risk Analysis tab's return history come from Yahoo Finance. Every projected-year cell beyond those "
        f"extracted anchors is a genuine Excel formula referencing the Assumptions tab, never a typed-in number."
    )
    ws.cell(row=row, column=2, value=about).font = openpyxl.styles.Font(size=10)
    ws.merge_cells(start_row=row, start_column=2, end_row=row + 2, end_column=8)
    ws.row_dimensions[row].height = 15
    row += 4

    # Author & model info sits right after "About" and before "Contents" --
    # moved up from the bottom of the sheet per this round's brief.
    S.style_section(ws, "AUTHOR & MODEL INFORMATION", row, 2, 6)
    row += 1
    info = [
        ("Author", "Niranjan Desai"),
        ("Built", date.today().strftime("%d %B %Y")),
        ("Purpose", "Research and educational use."),
        ("Data sources", "screener.in (ratios, peer data, quarterly results); Yahoo Finance (current price, daily return history); the company's own annual report filings (financial statements)."),
        ("Methodology", "Table Transformer (Microsoft, open-weight, free) for statement extraction; deterministic openpyxl formula-writing for every projection, DCF, comp, sensitivity, Monte Carlo and risk cell. No AI/LLM used to build or populate this workbook."),
    ]
    for label, value in info:
        ws.cell(row=row, column=2, value=label).font = openpyxl.styles.Font(bold=True)
        value_cell = ws.cell(row=row, column=3, value=value)
        value_cell.font = openpyxl.styles.Font(size=9)
        if label == "Author":
            value_cell.font = openpyxl.styles.Font(size=10, bold=True, color=S.AUTHOR_HIGHLIGHT_TEXT_COLOR)
            value_cell.fill = S.AUTHOR_HIGHLIGHT_FILL
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
        row += 1
    row += 1
    ws.cell(row=row, column=2,
            value="Figures in Rs crore unless stated. Disclaimer: this model is prepared for illustrative and "
                  "educational purposes only and does not constitute investment advice or a recommendation to "
                  "buy or sell any security.").font = S.placeholder_note_font()
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=8)
    row += 2

    S.style_section(ws, "CONTENTS", row, 2, 6)
    row += 1
    toc_by_name = dict(HOME_TOC)
    for i, sheet_name in enumerate(sheet_order):
        desc = toc_by_name.get(sheet_name, "")
        label_cell = ws.cell(row=row, column=2, value=f"{i + 1:02d}   {sheet_name}")
        label_cell.font = S.hyperlink_font(bold=True)
        label_cell.hyperlink = f"#'{sheet_name}'!A1"
        ws.cell(row=row, column=3, value=desc).font = openpyxl.styles.Font(size=9, italic=True)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
        row += 1
    row += 1

    S.style_section(ws, "COLOR KEY", row, 2, 6)
    row += 1
    color_key = [
        (S.input_font(), "Hardcoded input (extracted historical figure, or an assumption you can change)"),
        (S.formula_font(), "Same-sheet formula"),
        (S.link_font(), "Formula referencing another sheet in this workbook"),
        (S.check_font(), "Balance-check / validation row"),
        (S.hyperlink_font(), "Hyperlink (click to jump to that sheet)"),
    ]
    for font, label in color_key:
        swatch = ws.cell(row=row, column=2, value="Sample")
        swatch.font = font
        ws.cell(row=row, column=3, value=label).font = openpyxl.styles.Font(size=9)
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
        row += 1
    placeholder_swatch = ws.cell(row=row, column=2, value="0")
    placeholder_swatch.fill = S.PLACEHOLDER_FILL
    ws.cell(row=row, column=3,
            value="Pale-amber fill: not extracted from the filing, filled 0 as a placeholder -- verify manually.").font = openpyxl.styles.Font(size=9)
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
    row += 1
    flagged_swatch = ws.cell(row=row, column=2, value="!")
    flagged_swatch.border = S.FLAG_BORDER
    ws.cell(row=row, column=3,
            value="Thick orange border: this historical figure swung >60% year-on-year -- a hover comment explains, verify against the source filing.").font = openpyxl.styles.Font(size=9)
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
    row += 1
    green_swatch = ws.cell(row=row, column=2, value="Name")
    green_swatch.font = openpyxl.styles.Font(bold=True, color=S.AUTHOR_HIGHLIGHT_TEXT_COLOR)
    green_swatch.fill = S.AUTHOR_HIGHLIGHT_FILL
    ws.cell(row=row, column=3,
            value="Green fill: the author's own byline -- on every tab's title row, and above, under Author & Model Information.").font = openpyxl.styles.Font(size=9)
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=8)
    row += 2

    # Sources -- every dataset this workbook actually pulled from, numbered
    # and hyperlinked straight to it, so any figure on the sheet can be
    # traced back to where it came from.
    S.style_section(ws, "SOURCES", row, 2, 6)
    row += 1
    sources: list[tuple[str, str | None]] = []
    for src in m.report_sources:
        sources.append((f"{m.company_name} -- {src['label']} (annual report, PDF)", src.get("url")))
    if not m.report_sources:
        sources.append((f"{m.company_name} -- annual report filing (financial statements)", None))
    if m.screener_url:
        sources.append(("screener.in -- trading multiples, peer data, quarterly results",
                         f"https://www.screener.in{m.screener_url}"))
    if m.price_series is not None:
        sources.append((f"Yahoo Finance -- daily closing price history ({m.price_series.symbol}), "
                         f"for the current price and the Risk Analysis tab", None))
    sources.append(("Microsoft Table Transformer (open-weight, free) -- PDF table extraction",
                     "https://github.com/microsoft/table-transformer"))
    for i, (label, url) in enumerate(sources, start=1):
        cell = ws.cell(row=row, column=2, value=f"{i}.  {label}")
        cell.font = S.hyperlink_font() if url else openpyxl.styles.Font(size=9)
        if url:
            cell.hyperlink = url
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=8)
        row += 1
    return ws


# ---------------------------------------------------------------- Assumptions

def _build_assumptions(wb, m: ModelInputs):
    ws = wb.create_sheet("Assumptions")
    n_proj = len(m.proj_cols)
    # The projected columns (where this sheet's Y1..Y5 driver values live)
    # start right after however many historical columns were found -- as
    # few as 1 (column D) or as many as 6 (column I), per _compute_cols --
    # so a per-row note MUST go one column past the LAST projected column,
    # never at a fixed column letter: a hardcoded column J note collided
    # with the live Y2 value whenever more than 2 historical years were
    # extracted (e.g. Tata Steel's 6), silently replacing a number with a
    # string and breaking every downstream formula that reads that Y2
    # assumption (confirmed via a real GitHub Actions run producing
    # #VALUE!-propagating cells across Income Statement/Balance Sheet/Cash
    # Flow/DCF/Dashboard).
    last_data_col = openpyxl.utils.column_index_from_string(m.proj_cols[-1])
    note_col = last_data_col + 1
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 38
    for c in range(3, last_data_col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 12
    ws.column_dimensions[get_column_letter(note_col)].width = 55

    S.style_title(ws, f"{m.company_name} -- Model Assumptions & Drivers", 1, 8)
    ws.cell(row=2, column=2, value="All inputs below are editable (blue). Values market with a note are generic placeholders -- override before relying on the output.").font = S.placeholder_note_font()

    S.style_section(ws, "GROWTH & MARGIN ASSUMPTIONS", 4, 2, 6, fill=S.SECTION_FILL)
    ws.cell(row=5, column=2, value="Driver")
    for i, pc in enumerate(m.proj_cols):
        ws.cell(row=5, column=openpyxl.utils.column_index_from_string(pc), value=f"Y{i+1}").font = openpyxl.styles.Font(bold=True)

    rev_cur = hv(m.financials, "Profit and Loss", "revenue", "cur")
    rev_prior = hv(m.financials, "Profit and Loss", "revenue", "prior")
    default_growth = (rev_cur / rev_prior - 1) if (rev_cur and rev_prior) else 0.10
    if rev_cur and rev_prior:
        growth_note = "note: revenue approximated via Total Income (incl. other income) -- 'Revenue from operations' row wasn't cleanly extractable" if m.financials.get("Profit and Loss", {}).get("revenue_is_total_income_proxy") else None
    else:
        growth_note = "placeholder -- revenue history not extracted"

    pbt = hv(m.financials, "Profit and Loss", "pbt", "cur")
    interest = hv(m.financials, "Profit and Loss", "finance_costs", "cur")
    dep = hv(m.financials, "Profit and Loss", "depreciation", "cur")
    ebitda_hist = (pbt + interest + dep) if all(v is not None for v in (pbt, interest, dep)) else None
    default_margin = (ebitda_hist / rev_cur) if (ebitda_hist and rev_cur) else 0.14
    margin_note = None if (ebitda_hist and rev_cur) else "placeholder -- not derivable from extracted data"
    if margin_note is None and m.margin_pressure_flagged:
        default_margin = max(default_margin - 0.02, 0.01)
        margin_note = "nudged -2pp vs. historical: red-flag/sentiment scan flagged margin pressure in MD&A"

    tax_exp = hv(m.financials, "Profit and Loss", "tax_expense", "cur")
    default_tax = (tax_exp / pbt) if (tax_exp and pbt) else 0.25
    tax_note = None if (tax_exp and pbt) else "placeholder -- India corporate-tax-rate default"

    default_da_pct = (dep / rev_cur) if (dep and rev_cur) else 0.03
    da_note = None if (dep and rev_cur) else "placeholder"

    recv = hv(m.financials, "Balance Sheet", "trade_receivables", "cur")
    default_dso = (recv / rev_cur * 365) if (recv and rev_cur) else 45.0
    dso_note = None if (recv and rev_cur) else "placeholder"

    payables = hv(m.financials, "Balance Sheet", "trade_payables_outstanding", "cur")
    default_dpo = (payables / rev_cur * 365) if (payables and rev_cur) else 40.0
    dpo_note = None if (payables and rev_cur) else "placeholder (proxied off revenue, not COGS -- COGS is not reliably extracted)"

    inv = hv(m.financials, "Balance Sheet", "inventories", "cur")
    default_invdays = (inv / rev_cur * 365) if (inv and rev_cur) else 30.0
    inv_note = None if (inv and rev_cur) else "placeholder"

    debt = hv(m.financials, "Balance Sheet", "borrowings", "cur")
    default_int_rate = (interest / debt) if (interest and debt) else 0.08
    int_note = None if (interest and debt) else "placeholder"

    rows = [
        (6, "Revenue growth %", default_growth, S.PERCENT_FMT, growth_note),
        (7, "EBITDA margin %", default_margin, S.PERCENT_FMT, margin_note),
        (8, "Tax rate %", default_tax, S.PERCENT_FMT, tax_note),
        (9, "D&A % of revenue", default_da_pct, S.PERCENT_FMT, da_note),
        (10, "Capex % of revenue", 0.04, S.PERCENT_FMT, "placeholder -- capex is not reliably extractable (Cash Flow Statement extraction is the weakest part of table extraction; see README)"),
        (11, "Dividend payout %", 0.10, S.PERCENT_FMT, "placeholder -- dividend history not extracted"),
        (12, "Days Sales Outstanding (DSO)", default_dso, "0.0", dso_note),
        (13, "Days Payable Outstanding (DPO)", default_dpo, "0.0", dpo_note),
        (14, "Inventory Days", default_invdays, "0.0", inv_note),
        (15, "Interest rate on debt %", default_int_rate, S.PERCENT_FMT, int_note),
    ]
    # Growth fades toward a steadier long-run rate whenever it is seeded from
    # real extracted history -- including the total-income-proxy case, which
    # is still a real historical growth figure, just an approximated one.
    # It does NOT fade in the true no-history placeholder case (flat 10%).
    growth_should_fade = bool(rev_cur and rev_prior)
    fade_explainer = ("faded from the latest actual YoY growth toward a steadier long-run rate by "
                       "Y5 -- holding one year's growth flat for 5 years would compound unrealistically")

    for row, label, val, fmt, note in rows:
        S.write_label(ws, row, 2, label)
        for yi, pc in enumerate(m.proj_cols):
            cell = ws[f"{pc}{row}"]
            if row == 6 and growth_should_fade:
                terminal_proxy = 0.04
                faded = val + (terminal_proxy * 1.5 - val) * (yi / (n_proj - 1))
                cell.value = round(faded, 4)
            else:
                cell.value = round(val, 4)
            cell.font = S.input_font()
            cell.number_format = fmt
        row_note = note
        if row == 6 and growth_should_fade:
            row_note = f"{note} | {fade_explainer}" if note else fade_explainer
        if row_note:
            ws.cell(row=row, column=note_col, value=row_note).font = S.placeholder_note_font()

    S.style_section(ws, "WACC & VALUATION INPUTS", 17, 2, 6, fill=S.SECTION_FILL)
    S.write_label(ws, 18, 2, "Risk-free rate %")
    S.write_input(ws, 18, 3, 0.07, S.PERCENT_FMT, note="placeholder -- India ~10Y G-sec proxy")
    S.write_label(ws, 19, 2, "Equity risk premium %")
    S.write_input(ws, 19, 3, 0.06, S.PERCENT_FMT, note="placeholder -- generic India ERP")
    S.write_label(ws, 20, 2, "Beta")
    S.write_input(ws, 20, 3, 1.00, "0.00", note="placeholder -- beta is not fetched (no free source wired up)")
    S.write_label(ws, 21, 2, "Cost of equity % (CAPM)")
    S.write_formula(ws, 21, 3, "=C18+C20*C19", S.PERCENT_FMT, bold=True)
    S.write_label(ws, 22, 2, "Pre-tax cost of debt %")
    S.write_formula(ws, 22, 3, "=C15", S.PERCENT_FMT)
    S.write_label(ws, 23, 2, "After-tax cost of debt %")
    S.write_formula(ws, 23, 3, "=C22*(1-C8)", S.PERCENT_FMT)

    equity_hist = (hv(m.financials, "Balance Sheet", "equity_share_capital", "cur") or 0) + (hv(m.financials, "Balance Sheet", "other_equity", "cur") or 0)
    default_debt_weight = (debt / (debt + equity_hist)) if (debt and equity_hist) else 0.20
    dw_note = None if (debt and equity_hist) else "placeholder"
    S.write_label(ws, 24, 2, "Debt weight D/(D+E) %")
    S.write_input(ws, 24, 3, round(default_debt_weight, 4), S.PERCENT_FMT, note=dw_note)
    S.write_label(ws, 25, 2, "Equity weight E/(D+E) %")
    S.write_formula(ws, 25, 3, "=1-C24", S.PERCENT_FMT)
    S.write_label(ws, 26, 2, "WACC %", bold=True)
    S.write_formula(ws, 26, 3, "=C25*C21+C24*C23", S.PERCENT_FMT, bold=True)
    S.write_label(ws, 27, 2, "Terminal growth rate (Gordon) %")
    S.write_input(ws, 27, 3, 0.04, S.PERCENT_FMT, note="placeholder -- long-run nominal-GDP-ish proxy for India")

    peer_pes = [p["pe"] for p in m.peer_comps if p.get("pe")]
    default_exit_mult = (sum(peer_pes) / len(peer_pes) * 0.6) if peer_pes else 8.0
    S.write_label(ws, 28, 2, "Exit EV/EBITDA multiple")
    S.write_input(ws, 28, 3, round(default_exit_mult, 2), S.MULTIPLE_FMT,
                  note="rough proxy: 0.6x average peer P/E" if peer_pes else "generic placeholder -- no peer P/E available to proxy off")

    hy_row = 30
    S.style_section(ws, "HALF-YEARLY RESULTS (if published)", hy_row, 2, 6, fill=S.SECTION_FILL)
    halves = _half_yearly_totals(m.quarterly)
    if halves:
        ws.cell(row=hy_row + 1, column=2,
                value="Indian exchanges require quarterly, not half-yearly, disclosure -- H1/H2 below are "
                      "Q1+Q2 and Q3+Q4 sums of screener.in's own published quarterly results.").font = S.placeholder_note_font()
        ws.merge_cells(start_row=hy_row + 1, start_column=2, end_row=hy_row + 1, end_column=8)
        headers = ["FY", "Half", "Sales (Rs cr)", "Net Profit (Rs cr)"]
        hdr_row = hy_row + 2
        for i, h in enumerate(headers):
            ws.cell(row=hdr_row, column=2 + i, value=h).font = openpyxl.styles.Font(bold=True)
        last_row = hdr_row
        for i, (fy, half, sales, pat) in enumerate(halves):
            rr_ = hdr_row + 1 + i
            last_row = rr_
            ws.cell(row=rr_, column=2, value=f"FY{fy}")
            ws.cell(row=rr_, column=3, value=half)
            S.write_input(ws, rr_, 4, round(sales, 2), S.ACCOUNTING_FMT)
            S.write_input(ws, rr_, 5, round(pat, 2), S.ACCOUNTING_FMT)
        notes_row = last_row + 2
    else:
        ws.cell(row=hy_row + 1, column=2,
                value="Not available -- no quarterly results found on screener.in for this company "
                      "(or a full H1/H2 pair wasn't published yet). Ask again once more quarters are filed.").font = S.placeholder_note_font()
        ws.merge_cells(start_row=hy_row + 1, start_column=2, end_row=hy_row + 1, end_column=8)
        notes_row = hy_row + 3

    S.style_section(ws, "NOTES", notes_row, 2, 6, fill=S.HISTORICAL_FILL)
    notes = [
        "Blue = hardcoded input (edit freely). Amber fill = no reliable historical base was extracted for this default -- it is a generic placeholder, verify before use.",
        "EBITDA margin default is back-solved from extracted PBT + Finance costs + Depreciation (a real accounting identity), not a separate extraction.",
        "Capex and Cash Flow Statement line items are NOT reliably extractable from the source PDF (documented limitation) -- Capex %, D&A roll-forward and the debt schedule below are therefore simplifying assumptions, not extracted facts.",
        "Debt is held flat across all projected years (no new issuance/repayment schedule) -- a deliberate simplification, not a forecast that debt will not change.",
        f"Historical columns span FY{m.hist_years[0]}-FY{m.hist_years[-1]} ({len(m.hist_years)} year(s)), built from up to 3 of the company's own annual reports (each already shows 2 years side by side) -- an older filing's figures are occasionally less cleanly extractable than the latest one's; spot-check the oldest 1-2 years against the source PDF before relying on them.",
    ]
    for i, n in enumerate(notes):
        ws.cell(row=notes_row + 1 + i, column=2, value=n).font = S.placeholder_note_font()
        ws.merge_cells(start_row=notes_row + 1 + i, start_column=2, end_row=notes_row + 1 + i, end_column=8)
    return ws


def _half_yearly_totals(quarterly: dict | None, max_halves: int = 4) -> list[tuple[int, str, float, float]]:
    """Sums screener.in's own quarterly Sales/Net Profit into H1 (Q1+Q2,
    i.e. the quarters ending Jun+Sep) and H2 (Q3+Q4, ending Dec+Mar) totals
    per fiscal year -- only for a half where BOTH its quarters were found
    with real (non-None) values. Returns the most recent `max_halves`
    complete halves, oldest first, as [(fy, "H1"|"H2", sales, net_profit)].
    Indian listed companies disclose quarterly, not half-yearly, results to
    the exchanges -- this is a derived, not a separately published, figure."""
    if not quarterly or not quarterly.get("dates"):
        return []

    def fy_half(date_str: str) -> tuple[int, str] | tuple[None, None]:
        y, mo, _ = (int(p) for p in date_str.split("-"))
        if mo in (6, 9):
            return y + 1, "H1"
        if mo == 12:
            return y + 1, "H2"
        if mo == 3:
            return y, "H2"
        return None, None

    buckets: dict[tuple[int, str], list] = {}
    dates, sales, nps = quarterly["dates"], quarterly.get("sales", []), quarterly.get("net_profit", [])
    for i, d in enumerate(dates):
        fy, half = fy_half(d)
        if fy is None:
            continue
        s = sales[i] if i < len(sales) else None
        p = nps[i] if i < len(nps) else None
        buckets.setdefault((fy, half), []).append((s, p))

    complete = []
    for (fy, half), quarters in sorted(buckets.items()):
        if len(quarters) == 2 and all(s is not None and p is not None for s, p in quarters):
            total_sales = sum(s for s, _ in quarters)
            total_pat = sum(p for _, p in quarters)
            complete.append((fy, half, total_sales, total_pat))
    return complete[-max_halves:]


# --------------------------------------------------------------- Income Statement

def _build_income_statement(wb, m: ModelInputs):
    ws = wb.create_sheet("Income Statement")
    for c, w in zip("AB" + "".join(m.all_cols), [2, 32] + [14] * len(m.all_cols)):
        ws.column_dimensions[c].width = w
    r = IS_ROWS
    S.style_title(ws, f"{m.company_name} -- Income Statement (Rs crore)", 1, 9)
    ws.cell(row=2, column=2, value="Pale-amber historical cells: not extracted from the source filing, filled 0 as a placeholder. "
            "A thick orange border + hover comment: that figure swung >60% year-on-year -- verify against the source filing.").font = S.placeholder_note_font()
    S.style_section(ws, "INCOME STATEMENT", 4, 2, 8)
    _year_headers(ws, 5, m)

    labels = {r["revenue"]: "Revenue from operations", r["growth_memo"]: "  Revenue growth %",
              r["margin_memo"]: "  EBITDA margin %", r["ebitda"]: "EBITDA", r["da"]: "Less: Depreciation & amortisation",
              r["ebit"]: "EBIT", r["interest"]: "Less: Interest expense", r["pbt"]: "Profit before tax (PBT)",
              r["tax"]: "Less: Tax expense", r["pat"]: "Profit after tax (PAT)",
              r["dividends"]: "Less: Dividends paid", r["re_addition"]: "Retained earnings (addition)"}
    for row, text in labels.items():
        S.write_label(ws, row, 2, text, bold=(row in (r["ebitda"], r["pbt"], r["pat"])))

    pnl_series = m.financials_series.get("Profit and Loss", {})

    def sv(key, year):
        return pnl_series.get(key, {}).get(year)

    for i, col in enumerate(m.hist_cols):
        yr = m.hist_years[i]
        prev_yr = m.hist_years[i - 1] if i > 0 else None

        def whv(row, key):
            val = sv(key, yr)
            prev_val = sv(key, prev_yr) if prev_yr is not None else None
            _write_hist_input(ws, row, col, val, prev_value=prev_val, prev_year=prev_yr, cur_year=yr)
            return val

        whv(r["revenue"], "revenue")
        whv(r["da"], "depreciation")
        whv(r["interest"], "finance_costs")
        whv(r["pbt"], "pbt")
        whv(r["tax"], "tax_expense")
        whv(r["pat"], "pat")
        cidx = ws[f"{col}1"].column
        S.write_formula(ws, r["ebitda"], cidx, f"={col}{r['pbt']}+{col}{r['interest']}+{col}{r['da']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["ebit"], cidx, f"={col}{r['ebitda']}-{col}{r['da']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["margin_memo"], cidx, f"={col}{r['ebitda']}/{col}{r['revenue']}", S.PERCENT_FMT)
        if i > 0:
            prev_col = m.hist_cols[i - 1]
            S.write_formula(ws, r["growth_memo"], cidx, f"={col}{r['revenue']}/{prev_col}{r['revenue']}-1", S.PERCENT_FMT)
        note = "n/a" if i < len(m.hist_cols) - 1 else "n/a -- historical dividend payout not reliably extracted"
        ws.cell(row=r["dividends"], column=cidx, value=note).font = S.placeholder_note_font()

    for i, col in enumerate(m.proj_cols):
        prev = m.hist_cols[-1] if i == 0 else m.proj_cols[i - 1]
        S.write_formula(ws, r["revenue"], ws[f"{col}1"].column, f"={prev}{r['revenue']}*(1+Assumptions!{col}6)", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["growth_memo"], ws[f"{col}1"].column, f"={col}{r['revenue']}/{prev}{r['revenue']}-1", S.PERCENT_FMT)
        S.write_formula(ws, r["ebitda"], ws[f"{col}1"].column, f"={col}{r['revenue']}*Assumptions!{col}7", S.ACCOUNTING_FMT, bold=True, cross_sheet=True)
        S.write_formula(ws, r["margin_memo"], ws[f"{col}1"].column, f"={col}{r['ebitda']}/{col}{r['revenue']}", S.PERCENT_FMT)
        S.write_formula(ws, r["da"], ws[f"{col}1"].column, f"={col}{r['revenue']}*Assumptions!{col}9", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["ebit"], ws[f"{col}1"].column, f"={col}{r['ebitda']}-{col}{r['da']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["interest"], ws[f"{col}1"].column, f"='Balance Sheet'!${m.hist_cols[-1]}${BS_ROWS['borrowings']}*Assumptions!{col}15", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["pbt"], ws[f"{col}1"].column, f"={col}{r['ebit']}-{col}{r['interest']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["tax"], ws[f"{col}1"].column, f"={col}{r['pbt']}*Assumptions!{col}8", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["pat"], ws[f"{col}1"].column, f"={col}{r['pbt']}-{col}{r['tax']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["dividends"], ws[f"{col}1"].column, f"={col}{r['pat']}*Assumptions!{col}11", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["re_addition"], ws[f"{col}1"].column, f"={col}{r['pat']}-{col}{r['dividends']}", S.ACCOUNTING_FMT)
    return ws


# --------------------------------------------------------------- Balance Sheet

def _build_balance_sheet(wb, m: ModelInputs):
    ws = wb.create_sheet("Balance Sheet")
    for c, w in zip("AB" + "".join(m.all_cols), [2, 32] + [14] * len(m.all_cols)):
        ws.column_dimensions[c].width = w
    r = BS_ROWS
    S.style_title(ws, f"{m.company_name} -- Balance Sheet (Rs crore, simplified)", 1, 9)
    ws.cell(row=2, column=2, value="Simplified operating balance sheet: carries only the lines that drive the cash-flow cycle. 'Other assets' absorbs Investments/Intangibles/other non-current & current assets not individually modeled -- it will NOT tie to the company's full reported Total Assets.").font = S.placeholder_note_font()
    ws.cell(row=3, column=2, value="Pale-amber historical cells: not extracted from the source filing, filled 0 as a placeholder. "
            "A thick orange border + hover comment: that figure swung >60% year-on-year -- verify against the source filing.").font = S.placeholder_note_font()
    S.style_section(ws, "ASSETS", 4, 2, 8)
    _year_headers(ws, 5, m)

    asset_labels = {r["ppe"]: "Property, plant & equipment (net)", r["cash"]: "Cash and cash equivalents",
                    r["trade_receivables"]: "Trade receivables", r["inventories"]: "Inventories",
                    r["other_assets_plug"]: "Other assets (plug -- Investments, intangibles, etc.)",
                    r["total_assets"]: "Total assets"}
    for row, text in asset_labels.items():
        S.write_label(ws, row, 2, text, bold=(row == r["total_assets"]))

    S.style_section(ws, "EQUITY & LIABILITIES", 12, 2, 8)
    eq_labels = {r["equity_share_capital"]: "Equity share capital", r["other_equity"]: "Other equity (reserves)",
                 r["total_equity"]: "Total equity", r["borrowings"]: "Borrowings",
                 r["trade_payables"]: "Trade payables", r["total_liabilities"]: "Total liabilities",
                 r["total_equity_and_liabilities"]: "Total equity & liabilities",
                 r["balance_check"]: "Balance check (Assets - E&L, should = 0)"}
    for row, text in eq_labels.items():
        S.write_label(ws, row, 2, text, bold=(row in (r["total_equity"], r["total_liabilities"], r["total_equity_and_liabilities"])))

    bs_series = m.financials_series.get("Balance Sheet", {})

    def sv(key, year):
        return bs_series.get(key, {}).get(year)

    for i, col in enumerate(m.hist_cols):
        yr = m.hist_years[i]
        prev_yr = m.hist_years[i - 1] if i > 0 else None

        def whv(row, key):
            val = sv(key, yr)
            prev_val = sv(key, prev_yr) if prev_yr is not None else None
            _write_hist_input(ws, row, col, val, prev_value=prev_val, prev_year=prev_yr, cur_year=yr)
            return val

        whv(r["ppe"], "ppe")
        whv(r["cash"], "cash")
        whv(r["trade_receivables"], "trade_receivables")
        whv(r["inventories"], "inventories")
        whv(r["equity_share_capital"], "equity_share_capital")
        whv(r["other_equity"], "other_equity")
        whv(r["borrowings"], "borrowings")
        whv(r["trade_payables"], "trade_payables_outstanding")
        S.write_formula(ws, r["other_assets_plug"], ws[f"{col}1"].column,
                         f"={col}{r['total_equity_and_liabilities']}-({col}{r['ppe']}+{col}{r['cash']}+{col}{r['trade_receivables']}+{col}{r['inventories']})",
                         S.ACCOUNTING_FMT)

    for i, col in enumerate(m.proj_cols):
        prev = m.hist_cols[-1] if i == 0 else m.proj_cols[i - 1]
        S.write_formula(ws, r["ppe"], ws[f"{col}1"].column,
                         f"={prev}{r['ppe']}+'Cash Flow'!{col}{CF_ROWS['capex']}-'Income Statement'!{col}{IS_ROWS['da']}",
                         S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["cash"], ws[f"{col}1"].column, f"='Cash Flow'!{col}{CF_ROWS['closing_cash']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["trade_receivables"], ws[f"{col}1"].column,
                         f"='Income Statement'!{col}{IS_ROWS['revenue']}/365*Assumptions!{col}12", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["inventories"], ws[f"{col}1"].column,
                         f"='Income Statement'!{col}{IS_ROWS['revenue']}/365*Assumptions!{col}14", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["other_assets_plug"], ws[f"{col}1"].column, f"={prev}{r['other_assets_plug']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["equity_share_capital"], ws[f"{col}1"].column, f"={prev}{r['equity_share_capital']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["other_equity"], ws[f"{col}1"].column,
                         f"={prev}{r['other_equity']}+'Income Statement'!{col}{IS_ROWS['re_addition']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["borrowings"], ws[f"{col}1"].column, f"={prev}{r['borrowings']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["trade_payables"], ws[f"{col}1"].column,
                         f"='Income Statement'!{col}{IS_ROWS['revenue']}/365*Assumptions!{col}13", S.ACCOUNTING_FMT, cross_sheet=True)

    for col in m.all_cols:
        cidx = ws[f"{col}1"].column
        S.write_formula(ws, r["total_assets"], cidx,
                         f"={col}{r['ppe']}+{col}{r['cash']}+{col}{r['trade_receivables']}+{col}{r['inventories']}+{col}{r['other_assets_plug']}",
                         S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["total_equity"], cidx, f"={col}{r['equity_share_capital']}+{col}{r['other_equity']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["total_liabilities"], cidx, f"={col}{r['borrowings']}+{col}{r['trade_payables']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["total_equity_and_liabilities"], cidx, f"={col}{r['total_equity']}+{col}{r['total_liabilities']}", S.ACCOUNTING_FMT, bold=True)
        cell = ws.cell(row=r["balance_check"], column=cidx, value=f"={col}{r['total_assets']}-{col}{r['total_equity_and_liabilities']}")
        cell.font = S.check_font()
        cell.number_format = S.ACCOUNTING_FMT
    return ws


# --------------------------------------------------------------- Cash Flow

def _build_cash_flow(wb, m: ModelInputs):
    ws = wb.create_sheet("Cash Flow")
    # Notes on this sheet go one column past the LAST actual data column
    # (which can be anywhere from G to M depending on how many historical
    # years were extracted -- see _compute_cols), never a fixed column
    # letter: a hardcoded column J note collided with a live projected-year
    # value (capex/dividends/debt) for any company with 3+ historical
    # years, silently replacing a number with a string and breaking every
    # downstream formula that reads it (the same bug class fixed on the
    # Assumptions tab).
    note_col_idx = openpyxl.utils.column_index_from_string(m.all_cols[-1]) + 1
    note_col = get_column_letter(note_col_idx)
    for c, w in zip("AB" + "".join(m.all_cols) + note_col, [2, 32] + [14] * len(m.all_cols) + [55]):
        ws.column_dimensions[c].width = w
    r = CF_ROWS
    S.style_title(ws, f"{m.company_name} -- Cash Flow Statement (Rs crore)", 1, 9)
    S.style_section(ws, "CASH FLOW FROM OPERATIONS", 4, 2, 8)
    _year_headers(ws, 5, m)

    labels = {r["pat"]: "Profit after tax (PAT)", r["da"]: "Add: Depreciation & amortisation",
              r["delta_recv"]: "(Increase)/decrease in trade receivables", r["delta_payables"]: "Increase/(decrease) in trade payables",
              r["delta_inventory"]: "(Increase)/decrease in inventories", r["cfo"]: "Cash flow from operations (CFO)"}
    for row, text in labels.items():
        S.write_label(ws, row, 2, text, bold=(row == r["cfo"]))
    S.write_label(ws, r["capex"] - 1, 2, "CASH FLOW FROM INVESTING", bold=True)
    ws.cell(row=r["capex"] - 1, column=2).fill = S.STATEMENT_HEADER_FILL
    S.write_label(ws, r["capex"], 2, "Less: Capital expenditure")
    S.write_label(ws, r["cfi"], 2, "Cash flow from investing (CFI)", bold=True)

    S.write_label(ws, r["dividends_paid"] - 1, 2, "CASH FLOW FROM FINANCING", bold=True)
    ws.cell(row=r["dividends_paid"] - 1, column=2).fill = S.STATEMENT_HEADER_FILL
    S.write_label(ws, r["dividends_paid"], 2, "Less: Dividends paid")
    S.write_label(ws, r["debt_raised"], 2, "Debt raised / (repaid)")
    S.write_label(ws, r["cff"], 2, "Cash flow from financing (CFF)", bold=True)

    S.write_label(ws, r["net_change_cash"], 2, "Net change in cash", bold=True)
    S.write_label(ws, r["opening_cash"], 2, "Opening cash balance")
    S.write_label(ws, r["closing_cash"], 2, "Closing cash balance", bold=True)

    # Oldest historical column: no prior-year balance sheet to diff against.
    ws.cell(row=r["pat"], column=ws[f"{m.hist_cols[0]}1"].column,
            value="n/a -- no prior-year balance sheet available to compute opening deltas").font = S.placeholder_note_font()

    for i, col in enumerate(m.hist_cols[1:], start=1):
        prev = m.hist_cols[i - 1]
        cidx = ws[f"{col}1"].column
        S.write_formula(ws, r["pat"], cidx, f"='Income Statement'!{col}{IS_ROWS['pat']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["da"], cidx, f"='Income Statement'!{col}{IS_ROWS['da']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["delta_recv"], cidx, f"=-('Balance Sheet'!{col}{BS_ROWS['trade_receivables']}-'Balance Sheet'!{prev}{BS_ROWS['trade_receivables']})", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["delta_payables"], cidx, f"=('Balance Sheet'!{col}{BS_ROWS['trade_payables']}-'Balance Sheet'!{prev}{BS_ROWS['trade_payables']})", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["delta_inventory"], cidx, f"=-('Balance Sheet'!{col}{BS_ROWS['inventories']}-'Balance Sheet'!{prev}{BS_ROWS['inventories']})", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["cfo"], cidx, f"={col}{r['pat']}+{col}{r['da']}+{col}{r['delta_recv']}+{col}{r['delta_payables']}+{col}{r['delta_inventory']}", S.ACCOUNTING_FMT, bold=True)
        S.write_input(ws, r["capex"], cidx, 0, S.ACCOUNTING_FMT)
        if i == 1:
            ws.cell(row=r["capex"], column=note_col_idx, value="placeholder -- Capex not reliably extractable from the Cash Flow Statement (known table-extraction limitation)").font = S.placeholder_note_font()
        S.write_formula(ws, r["cfi"], cidx, f"=-{col}{r['capex']}", S.ACCOUNTING_FMT, bold=True)
        S.write_input(ws, r["dividends_paid"], cidx, 0, S.ACCOUNTING_FMT)
        if i == 1:
            ws.cell(row=r["dividends_paid"], column=note_col_idx, value="placeholder -- actual historical dividend outflow not extracted").font = S.placeholder_note_font()
        S.write_input(ws, r["debt_raised"], cidx, 0, S.ACCOUNTING_FMT)
        S.write_formula(ws, r["cff"], cidx, f"=-{col}{r['dividends_paid']}+{col}{r['debt_raised']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["net_change_cash"], cidx, f"={col}{r['cfo']}+{col}{r['cfi']}+{col}{r['cff']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["opening_cash"], cidx, f"='Balance Sheet'!{prev}{BS_ROWS['cash']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["closing_cash"], cidx, f"={col}{r['opening_cash']}+{col}{r['net_change_cash']}", S.ACCOUNTING_FMT, bold=True)

    for i, col in enumerate(m.proj_cols):
        prev = m.hist_cols[-1] if i == 0 else m.proj_cols[i - 1]
        cidx = ws[f"{col}1"].column
        S.write_formula(ws, r["pat"], cidx, f"='Income Statement'!{col}{IS_ROWS['pat']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["da"], cidx, f"='Income Statement'!{col}{IS_ROWS['da']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["delta_recv"], cidx, f"=-('Balance Sheet'!{col}{BS_ROWS['trade_receivables']}-'Balance Sheet'!{prev}{BS_ROWS['trade_receivables']})", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["delta_payables"], cidx, f"=('Balance Sheet'!{col}{BS_ROWS['trade_payables']}-'Balance Sheet'!{prev}{BS_ROWS['trade_payables']})", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["delta_inventory"], cidx, f"=-('Balance Sheet'!{col}{BS_ROWS['inventories']}-'Balance Sheet'!{prev}{BS_ROWS['inventories']})", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["cfo"], cidx, f"={col}{r['pat']}+{col}{r['da']}+{col}{r['delta_recv']}+{col}{r['delta_payables']}+{col}{r['delta_inventory']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["capex"], cidx, f"='Income Statement'!{col}{IS_ROWS['revenue']}*Assumptions!{col}10", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["cfi"], cidx, f"=-{col}{r['capex']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["dividends_paid"], cidx, f"='Income Statement'!{col}{IS_ROWS['dividends']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_input(ws, r["debt_raised"], cidx, 0, S.ACCOUNTING_FMT)
        if i == 0:
            ws.cell(row=r["debt_raised"], column=note_col_idx,
                    value="assumed flat for the historical baseline year and held flat across all projected years "
                    "(simplification -- no issuance/repayment schedule)").font = S.placeholder_note_font()
        S.write_formula(ws, r["cff"], cidx, f"=-{col}{r['dividends_paid']}+{col}{r['debt_raised']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["net_change_cash"], cidx, f"={col}{r['cfo']}+{col}{r['cfi']}+{col}{r['cff']}", S.ACCOUNTING_FMT, bold=True)
        if i == 0:
            S.write_formula(ws, r["opening_cash"], cidx, f"='Balance Sheet'!{m.hist_cols[-1]}{BS_ROWS['cash']}", S.ACCOUNTING_FMT, cross_sheet=True)
        else:
            S.write_formula(ws, r["opening_cash"], cidx, f"={prev}{r['closing_cash']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["closing_cash"], cidx, f"={col}{r['opening_cash']}+{col}{r['net_change_cash']}", S.ACCOUNTING_FMT, bold=True)
    return ws


# --------------------------------------------------------------- DCF

def _build_dcf(wb, m: ModelInputs):
    ws = wb.create_sheet("DCF")
    for c, w in zip("AB" + "".join(m.all_cols), [2, 36] + [14] * len(m.all_cols)):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- DCF Valuation (Rs crore)", 1, 9)
    S.style_section(ws, "UNLEVERED FREE CASH FLOW", 4, 2, 8)
    _year_headers(ws, 5, m)
    for col in m.hist_cols:
        ws.cell(row=5, column=ws[f"{col}1"].column, value="n/a (forward-looking only)").font = S.placeholder_note_font()

    rr = {}
    row = 6
    labels_and_keys = [
        ("ebit", "EBIT"), ("tax_on_ebit", "Less: Tax on EBIT"), ("nopat", "NOPAT"),
        ("da", "Add: Depreciation & amortisation"), ("capex", "Less: Capital expenditure"),
        ("wc_effect", "+/- Working capital cash effect"), ("fcf", "Unlevered free cash flow (FCF)"),
        ("period", "Discount period (n, years)"), ("disc_factor", "Discount factor = 1/(1+WACC)^n"),
        ("pv_fcf", "PV of FCF"),
    ]
    for key, label in labels_and_keys:
        rr[key] = row
        S.write_label(ws, row, 2, label, bold=(key in ("nopat", "fcf", "pv_fcf")))
        row += 1

    for i, col in enumerate(m.proj_cols):
        cidx = ws[f"{col}1"].column
        S.write_formula(ws, rr["ebit"], cidx, f"='Income Statement'!{col}{IS_ROWS['ebit']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, rr["tax_on_ebit"], cidx, f"={col}{rr['ebit']}*Assumptions!{col}8", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, rr["nopat"], cidx, f"={col}{rr['ebit']}-{col}{rr['tax_on_ebit']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, rr["da"], cidx, f"='Income Statement'!{col}{IS_ROWS['da']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, rr["capex"], cidx, f"='Cash Flow'!{col}{CF_ROWS['capex']}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, rr["wc_effect"], cidx,
                         f"='Cash Flow'!{col}{CF_ROWS['delta_recv']}+'Cash Flow'!{col}{CF_ROWS['delta_payables']}+'Cash Flow'!{col}{CF_ROWS['delta_inventory']}",
                         S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, rr["fcf"], cidx,
                         f"={col}{rr['nopat']}+{col}{rr['da']}-{col}{rr['capex']}+{col}{rr['wc_effect']}",
                         S.ACCOUNTING_FMT, bold=True)
        S.write_input(ws, rr["period"], cidx, i + 1, "0")
        S.write_formula(ws, rr["disc_factor"], cidx, f"=1/(1+Assumptions!$C$26)^{col}{rr['period']}", "0.000", cross_sheet=True)
        S.write_formula(ws, rr["pv_fcf"], cidx, f"={col}{rr['fcf']}*{col}{rr['disc_factor']}", S.ACCOUNTING_FMT, bold=True)

    last_col = m.proj_cols[-1]
    row += 1
    sum_pv_row = row
    S.write_label(ws, row, 2, "Sum of PV of explicit FCFs (Y1-Y5)", bold=True)
    S.write_formula(ws, row, 3, f"=SUM({m.proj_cols[0]}{rr['pv_fcf']}:{last_col}{rr['pv_fcf']})", S.ACCOUNTING_FMT, bold=True)
    row += 2

    S.style_section(ws, "TERMINAL VALUE (both methods shown)", row, 2, 8)
    row += 1
    S.write_label(ws, row, 2, "Method"); ws.cell(row=row, column=4, value="Gordon Growth").font = openpyxl.styles.Font(bold=True)
    ws.cell(row=row, column=5, value="Exit Multiple").font = openpyxl.styles.Font(bold=True)
    row += 1
    terminal_growth_row = row
    S.write_label(ws, row, 2, "Terminal driver (g for Gordon / multiple for Exit)")
    S.write_formula(ws, row, 4, "=Assumptions!$C$27", S.PERCENT_FMT, cross_sheet=True)
    exit_mult_row = row
    S.write_formula(ws, row, 5, "=Assumptions!$C$28", S.MULTIPLE_FMT, cross_sheet=True)
    row += 1
    S.write_label(ws, row, 2, "Terminal value", bold=True)
    tv_row = row
    S.write_formula(ws, row, 4, f"={last_col}{rr['fcf']}*(1+D{terminal_growth_row})/(Assumptions!$C$26-D{terminal_growth_row})", S.ACCOUNTING_FMT, bold=True, cross_sheet=True)
    S.write_formula(ws, row, 5, f"='Income Statement'!{last_col}{IS_ROWS['ebitda']}*E{exit_mult_row}", S.ACCOUNTING_FMT, bold=True, cross_sheet=True)
    row += 1
    S.write_label(ws, row, 2, "PV of terminal value")
    pv_tv_row = row
    S.write_formula(ws, row, 4, f"=D{tv_row}*{last_col}{rr['disc_factor']}", S.ACCOUNTING_FMT)
    S.write_formula(ws, row, 5, f"=E{tv_row}*{last_col}{rr['disc_factor']}", S.ACCOUNTING_FMT)
    row += 2

    S.style_section(ws, "ENTERPRISE & EQUITY VALUE", row, 2, 8)
    row += 1
    ev_row = row
    S.write_label(ws, row, 2, "Enterprise value (Sum PV FCF + PV Terminal Value)", bold=True)
    S.write_formula(ws, row, 4, f"=C{sum_pv_row}+D{pv_tv_row}", S.ACCOUNTING_FMT, bold=True)
    S.write_formula(ws, row, 5, f"=C{sum_pv_row}+E{pv_tv_row}", S.ACCOUNTING_FMT, bold=True)
    row += 1
    net_debt_row = row
    S.write_label(ws, row, 2, "Less: Net debt (Borrowings - Cash, latest actual)")
    S.write_formula(ws, row, 4, f"='Balance Sheet'!{m.hist_cols[-1]}{BS_ROWS['borrowings']}-'Balance Sheet'!{m.hist_cols[-1]}{BS_ROWS['cash']}", S.ACCOUNTING_FMT, cross_sheet=True)
    S.write_formula(ws, row, 5, f"=D{net_debt_row}", S.ACCOUNTING_FMT)
    row += 1
    eqv_row = row
    S.write_label(ws, row, 2, "Equity value", bold=True)
    S.write_formula(ws, row, 4, f"=D{ev_row}-D{net_debt_row}", S.ACCOUNTING_FMT, bold=True)
    S.write_formula(ws, row, 5, f"=E{ev_row}-E{net_debt_row}", S.ACCOUNTING_FMT, bold=True)
    row += 1
    shares_row = row
    S.write_label(ws, row, 2, "Shares outstanding (crore)")
    shares_val = m.shares_outstanding_cr if m.shares_outstanding_cr else 1.0
    shares_note = None if m.shares_outstanding_cr else "placeholder -- could not derive from Market Cap / Price (fetch_ratios() data missing)"
    S.write_input(ws, row, 4, round(shares_val, 4), "0.00", note=shares_note)
    row += 1
    per_share_row = row
    S.write_label(ws, row, 2, "Implied value per share (Rs)", bold=True)
    S.write_formula(ws, row, 4, f"=D{eqv_row}/D{shares_row}", S.PRICE_FMT, bold=True)
    S.write_formula(ws, row, 5, f"=E{eqv_row}/D{shares_row}", S.PRICE_FMT, bold=True)
    row += 1
    S.write_label(ws, row, 2, "Current market price (Rs)")
    price_val = m.current_price if m.current_price else 0.0
    S.write_input(ws, row, 4, price_val, S.PRICE_FMT, note=None if m.current_price else "not available")
    current_price_row = row
    row += 1
    S.write_label(ws, row, 2, "Implied upside / (downside) vs. current price")
    S.write_formula(ws, row, 4, f"=D{per_share_row}/D{current_price_row}-1", S.PERCENT_FMT)
    S.write_formula(ws, row, 5, f"=E{per_share_row}/D{current_price_row}-1", S.PERCENT_FMT)

    ws.freeze_panes = "C6"
    return ws, {"wacc_cell": "Assumptions!$C$26", "sum_pv_row": sum_pv_row, "last_col": last_col,
                "fcf_row": rr["fcf"], "disc_period_row": rr["period"], "tv_row": tv_row,
                "terminal_growth_row": terminal_growth_row, "exit_mult_row": exit_mult_row,
                "net_debt_row": net_debt_row, "shares_row": shares_row, "per_share_row": per_share_row,
                "current_price_row": current_price_row}


# --------------------------------------------------------------- Comps

def _build_comps(wb, m: ModelInputs, dcf_refs: dict):
    ws = wb.create_sheet("Comps")
    for c, w in zip("ABCDEF", [2, 28, 12, 12, 12, 14]):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- Relative Valuation (Peer Comps)", 1, 6)
    S.style_section(ws, "PEER TRADING MULTIPLES", 3, 2, 5)
    headers = ["Company", "P/E", "ROE %", "ROCE %", "EV/EBITDA"]
    for i, h in enumerate(headers):
        ws.cell(row=4, column=2 + i, value=h).font = openpyxl.styles.Font(bold=True)

    row = 5
    for peer in m.peer_comps:
        S.write_input(ws, row, 2, peer.get("name", "Peer"))
        if peer.get("pe") is not None:
            S.write_input(ws, row, 3, peer["pe"], S.MULTIPLE_FMT)
        else:
            ws.cell(row=row, column=3, value="n/a")
        if peer.get("roe") is not None:
            S.write_input(ws, row, 4, peer["roe"] / 100, S.PERCENT_FMT)
        else:
            ws.cell(row=row, column=4, value="n/a")
        if peer.get("roce") is not None:
            S.write_input(ws, row, 5, peer["roce"] / 100, S.PERCENT_FMT)
        else:
            ws.cell(row=row, column=5, value="n/a")
        if peer.get("ev_ebitda") is not None:
            S.write_input(ws, row, 6, peer["ev_ebitda"], S.MULTIPLE_FMT)
        else:
            ws.cell(row=row, column=6, value="n/a").font = S.placeholder_note_font()
        row += 1

    first_peer_row, last_peer_row = 5, row - 1
    row += 1
    avg_row = row
    S.write_label(ws, row, 2, "Peer average", bold=True)
    S.write_formula(ws, row, 3, f"=AVERAGE(C{first_peer_row}:C{last_peer_row})", S.MULTIPLE_FMT, bold=True)
    S.write_formula(ws, row, 6, f"=IFERROR(AVERAGE(F{first_peer_row}:F{last_peer_row}),\"n/a\")", S.MULTIPLE_FMT, bold=True)
    row += 1
    median_row = row
    S.write_label(ws, row, 2, "Peer median", bold=True)
    S.write_formula(ws, row, 3, f"=MEDIAN(C{first_peer_row}:C{last_peer_row})", S.MULTIPLE_FMT, bold=True)
    S.write_formula(ws, row, 6, f"=IFERROR(MEDIAN(F{first_peer_row}:F{last_peer_row}),\"n/a\")", S.MULTIPLE_FMT, bold=True)
    row += 2

    has_ev_ebitda = any(p.get("ev_ebitda") is not None for p in m.peer_comps)
    if not has_ev_ebitda:
        ws.cell(row=row, column=2,
                value="EV/EBITDA comps: not available -- screener.in's free ratios panel (the data source used here) does not publish EV/EBITDA for any of these companies. P/E-based comps below are the reliable range; treat the EV/EBITDA column as a known coverage gap, not a zero.").font = S.placeholder_note_font()
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
        row += 2

    S.style_section(ws, "IMPLIED VALUATION FROM COMPS", row, 2, 5)
    row += 1
    eps_row = row
    S.write_label(ws, row, 2, "Subject EPS (latest actual, Rs)")
    S.write_formula(ws, row, 3, f"='Income Statement'!{m.hist_cols[-1]}{IS_ROWS['pat']}/DCF!D{dcf_refs['shares_row']}", S.PRICE_FMT, cross_sheet=True)
    row += 1
    pe_val_row = row
    S.write_label(ws, row, 2, "Implied value/share -- P/E method (peer avg x EPS)", bold=True)
    S.write_formula(ws, row, 3, f"=C{avg_row}*C{eps_row}", S.PRICE_FMT, bold=True)
    row += 1
    ebitda_val_row = row
    S.write_label(ws, row, 2, "Implied value/share -- EV/EBITDA method", bold=True)
    if has_ev_ebitda:
        S.write_formula(
            ws, row, 3,
            f"=(F{avg_row}*'Income Statement'!{m.hist_cols[-1]}{IS_ROWS['ebitda']}-DCF!D{dcf_refs['net_debt_row']})/DCF!D{dcf_refs['shares_row']}",
            S.PRICE_FMT, bold=True, cross_sheet=True)
    else:
        ws.cell(row=row, column=3, value="n/a -- see coverage note above").font = S.placeholder_note_font()
    row += 2
    S.write_label(ws, row, 2, "Comps valuation range (low-high across available methods)", bold=True)
    low_row_formula = f"MIN(C{pe_val_row}" + (f",C{ebitda_val_row}" if has_ev_ebitda else "") + ")"
    high_row_formula = f"MAX(C{pe_val_row}" + (f",C{ebitda_val_row}" if has_ev_ebitda else "") + ")"
    S.write_formula(ws, row, 3, f"={low_row_formula}", S.PRICE_FMT, bold=True)
    ws.cell(row=row, column=4, value="to").alignment = openpyxl.styles.Alignment(horizontal="center")
    S.write_formula(ws, row, 5, f"={high_row_formula}", S.PRICE_FMT, bold=True)
    return ws, {"pe_val_row": pe_val_row, "ebitda_val_row": ebitda_val_row, "has_ev_ebitda": has_ev_ebitda,
                "comps_range_row": row}


# --------------------------------------------------------------- Sensitivity

def _build_sensitivity(wb, m: ModelInputs, dcf_refs: dict):
    ws = wb.create_sheet("Sensitivity")
    for c, w in zip("ABCDEFG", [2, 14, 14, 14, 14, 14, 14]):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- Sensitivity Analysis (implied value/share, Rs)", 1, 7)
    ws.cell(row=2, column=2,
            value="Each cell is a fully recomputed DCF at that WACC/terminal-value-driver combination (live formulas, not a cached data table) -- changing any Assumptions input updates the whole grid.").font = S.placeholder_note_font()

    fcf_row, period_row = dcf_refs["fcf_row"], dcf_refs["disc_period_row"]
    net_debt_cell = f"DCF!$D${dcf_refs['net_debt_row']}"
    shares_cell = f"DCF!$D${dcf_refs['shares_row']}"
    fcf_range = f"DCF!${m.proj_cols[0]}${fcf_row}:${m.proj_cols[-1]}${fcf_row}"
    period_range = f"DCF!${m.proj_cols[0]}${period_row}:${m.proj_cols[-1]}${period_row}"
    last_fcf_cell = f"DCF!${m.proj_cols[-1]}${fcf_row}"
    last_period_cell = f"DCF!${m.proj_cols[-1]}${period_row}"

    def grid(title, row0, col_driver_label, col_driver_cell, col_offsets, col_fmt, tv_formula_fn):
        S.style_section(ws, title, row0, 2, 6)
        ws.cell(row=row0 + 1, column=2, value="WACC \\ " + col_driver_label).font = openpyxl.styles.Font(bold=True, size=9)
        wacc_cells, g_cells = [], []
        for j, off in enumerate(col_offsets):
            cc = openpyxl.utils.get_column_letter(3 + j)
            formula = f"={col_driver_cell}+({off})"
            S.write_formula(ws, row0 + 1, 3 + j, formula, col_fmt, bold=True, cross_sheet=True)
            g_cells.append(f"{cc}{row0+1}")
        wacc_offsets = [-0.01, -0.005, 0, 0.005, 0.01]
        for i, woff in enumerate(wacc_offsets):
            rr_ = row0 + 2 + i
            S.write_formula(ws, rr_, 2, f"=Assumptions!$C$26+({woff})", S.PERCENT_FMT, bold=True, cross_sheet=True)
            wacc_cells.append(f"$B${rr_}")
            for j in range(len(col_offsets)):
                cc = openpyxl.utils.get_column_letter(3 + j)
                wacc_ref = f"$B${rr_}"
                g_ref = f"{cc}${row0+1}"
                sum_pv = f"SUMPRODUCT({fcf_range},1/(1+{wacc_ref})^{period_range})"
                tv_formula = tv_formula_fn(wacc_ref, g_ref)
                pv_tv = f"({tv_formula})/(1+{wacc_ref})^{last_period_cell}"
                ev = f"({sum_pv}+{pv_tv})"
                per_share = f"=({ev}-{net_debt_cell})/{shares_cell}"
                cell = ws.cell(row=rr_, column=3 + j, value=per_share)
                cell.font = S.link_font()
                cell.number_format = S.PRICE_FMT
        heat_range = f"C{row0+2}:{openpyxl.utils.get_column_letter(2+len(col_offsets))}{row0+1+len(wacc_offsets)}"
        ws.conditional_formatting.add(heat_range, S.sensitivity_heatmap_rule())
        return row0 + 2 + len(wacc_offsets)

    next_row = grid(
        "WACC x TERMINAL GROWTH RATE (Gordon Growth method)", 4, "Terminal growth (g)",
        "Assumptions!$C$27", [-0.01, -0.005, 0, 0.005, 0.01], S.PERCENT_FMT,
        lambda wacc_ref, g_ref: f"{last_fcf_cell}*(1+{g_ref})/({wacc_ref}-{g_ref})",
    )
    grid(
        "WACC x EXIT EV/EBITDA MULTIPLE", next_row + 2, "Exit multiple",
        "Assumptions!$C$28", [-2, -1, 0, 1, 2], S.MULTIPLE_FMT,
        lambda wacc_ref, mult_ref: f"'Income Statement'!{m.proj_cols[-1]}{IS_ROWS['ebitda']}*{mult_ref}",
    )
    return ws


# --------------------------------------------------------------- Monte Carlo
#
# Structure, cell layout and formulas replicated directly from inspecting
# the author's own github.com/Nnd1106/anup-engineering-model workbook's
# "Monte-Carlo" sheet (openpyxl, not a guess): a DISTRIBUTION ASSUMPTIONS
# block feeding three Normal-distributed drivers (WACC, terminal growth,
# an FCF "performance multiplier" -- a catch-all for operating variance
# the DCF's point estimate can't capture) into 1,000 live trial rows, each
# using Excel's own NORM.INV(RAND(), mean, stdev) -- genuinely volatile,
# recalculating on every open/F9/edit, exactly like that model's own "Press
# F9 to run a new simulation" note says. This is standard spreadsheet
# Monte Carlo, not a model of any kind -- it stays within this project's
# "no AI at build or run time" rule the same way the rest of this workbook
# does: the *formulas themselves* are written once, deterministically, by
# this function; what varies on each recalculation is just RAND(), same as
# it would in any spreadsheet. A build-time, Python-seeded simulation would
# be reproducible but static -- a single snapshot baked into the file --
# which is a different, less useful tool than letting the user re-run the
# simulation live in their own copy, which is what the reference model
# does and what "Press F9" literally promises its reader.
#
# One simplification from the reference model: its value-per-share formula
# subtracts Gross Debt and adds back Cash as two separate linked cells;
# this project's DCF tab already nets those into one "Net debt" cell, so
# the trial formula below subtracts that single cell instead of repeating
# the same two-term arithmetic here.

N_MC_TRIALS = 1000
MC_TRIAL_START_ROW = 23


def _build_monte_carlo(wb, m: ModelInputs, dcf_refs: dict):
    ws = wb.create_sheet("Monte Carlo")
    for c, w in zip("ABCDEFGHI", [2, 30, 13, 13, 14, 13, 2, 22, 13]):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- Monte Carlo Simulation (DCF Value per Share)", 1, 6)
    ws.cell(row=2, column=2,
            value=f"{m.company_name}  |  Rs crore except per-share  |  Press F9 to run a new simulation "
                  f"({N_MC_TRIALS} live trials, Excel's own NORM.INV(RAND()) -- recalculates on every open/edit).").font = S.placeholder_note_font()

    fcf_row, period_row = dcf_refs["fcf_row"], dcf_refs["disc_period_row"]
    net_debt_cell = f"DCF!$D${dcf_refs['net_debt_row']}"
    shares_cell = f"DCF!$D${dcf_refs['shares_row']}"
    fcf_range = f"DCF!${m.proj_cols[0]}${fcf_row}:${m.proj_cols[-1]}${fcf_row}"
    period_range = f"DCF!${m.proj_cols[0]}${period_row}:${m.proj_cols[-1]}${period_row}"
    last_fcf_cell = f"DCF!${m.proj_cols[-1]}${fcf_row}"
    last_period_cell = f"DCF!${m.proj_cols[-1]}${period_row}"
    base_value_cell = f"DCF!$D${dcf_refs['per_share_row']}"
    cmp_cell = f"DCF!$D${dcf_refs['current_price_row']}"
    terminal_growth_cell = f"DCF!$D${dcf_refs['terminal_growth_row']}"

    # ---- Distribution assumptions ----
    S.style_section(ws, "DISTRIBUTION ASSUMPTIONS", 4, 1, 5)
    ws.cell(row=5, column=1, value="Variable").font = openpyxl.styles.Font(bold=True)
    ws.cell(row=5, column=2, value="Mean").font = openpyxl.styles.Font(bold=True)
    ws.cell(row=5, column=3, value="Std Dev").font = openpyxl.styles.Font(bold=True)
    ws.cell(row=5, column=4, value="Distribution").font = openpyxl.styles.Font(bold=True)
    ws.cell(row=5, column=5, value="Note").font = openpyxl.styles.Font(bold=True)

    ws.cell(row=6, column=1, value="WACC")
    S.write_formula(ws, 6, 2, f"=Assumptions!$C$26", S.PERCENT_FMT, cross_sheet=True)
    S.write_input(ws, 6, 3, 0.01, S.PERCENT_FMT)
    ws.cell(row=6, column=4, value="Normal")
    ws.cell(row=6, column=5, value="Std dev assumed, not extracted -- a generic uncertainty band").font = S.placeholder_note_font()
    wacc_mean_cell, wacc_sd_cell = "$B$6", "$C$6"

    ws.cell(row=7, column=1, value="Terminal Growth Rate")
    S.write_formula(ws, 7, 2, f"={terminal_growth_cell}", S.PERCENT_FMT, cross_sheet=True)
    S.write_input(ws, 7, 3, 0.0075, S.PERCENT_FMT)
    ws.cell(row=7, column=4, value="Normal")
    ws.cell(row=7, column=5, value="Std dev assumed, not extracted").font = S.placeholder_note_font()
    g_mean_cell, g_sd_cell = "$B$7", "$C$7"

    ws.cell(row=8, column=1, value="FCF Performance Multiplier")
    S.write_input(ws, 8, 2, 1.0, "0.00")
    S.write_input(ws, 8, 3, 0.1, "0.00")
    ws.cell(row=8, column=4, value="Normal")
    ws.cell(row=8, column=5, value="1.0 = DCF's own point-estimate FCF; spread models operating variance").font = S.placeholder_note_font()
    mult_mean_cell, mult_sd_cell = "$B$8", "$C$8"

    ws.cell(row=9, column=1, value="Number of Trials")
    S.write_input(ws, 9, 2, N_MC_TRIALS, "0")

    # ---- Base case (linked from DCF) ----
    # Columns B..F here are this sheet's own, holding only the 5 projected
    # years' FCF/discount-period inputs to each trial -- not the same
    # column scheme as the other tabs (which also carry historical years
    # starting at C), so the year labels are written directly rather than
    # via _year_headers (built for that other, wider scheme).
    S.style_section(ws, "BASE CASE (linked from DCF)", 11, 1, 6)
    for i in range(len(m.proj_cols)):
        hc = ws.cell(row=12, column=2 + i, value=f"FY{m.hist_years[-1] + i + 1}E")
        hc.font = openpyxl.styles.Font(bold=True)
        hc.alignment = openpyxl.styles.Alignment(horizontal="center")
    ws.cell(row=13, column=1, value="FCF (Rs cr)")
    ws.cell(row=14, column=1, value="Discount period (years)")
    for i, col in enumerate(m.proj_cols):
        dest_col = 2 + i
        S.write_formula(ws, 13, dest_col, f"=DCF!{col}{fcf_row}", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, 14, dest_col, f"=DCF!{col}{period_row}", "0", cross_sheet=True)
    ws.cell(row=15, column=1, value="Net debt (Rs cr)")
    S.write_formula(ws, 15, 2, f"={net_debt_cell}", S.ACCOUNTING_FMT, cross_sheet=True)
    ws.cell(row=16, column=1, value="Shares outstanding (crore)")
    S.write_formula(ws, 16, 2, f"={shares_cell}", "0.00", cross_sheet=True)
    ws.cell(row=17, column=1, value="Base value / share (Rs)", ).font = openpyxl.styles.Font(bold=True)
    S.write_formula(ws, 17, 2, f"={base_value_cell}", S.PRICE_FMT, bold=True, cross_sheet=True)
    ws.cell(row=18, column=1, value="Current market price (Rs)")
    S.write_formula(ws, 18, 2, f"={cmp_cell}", S.PRICE_FMT, cross_sheet=True)
    base_value_row, cmp_row = 17, 18

    # ---- Simulation results ----
    S.style_section(ws, "SIMULATION RESULTS (Rs / share)", 4, 8, 2)
    trial_range = f"$E${MC_TRIAL_START_ROW}:$E${MC_TRIAL_START_ROW + N_MC_TRIALS - 1}"
    result_labels = ["Trials", "Mean", "Median", "Std Dev", "Minimum", "Maximum",
                      "P5 (5th pctile)", "P25", "P75", "P95 (95th pctile)",
                      "Base value / share", "CMP", "P(Value > CMP)", "Mean Upside vs CMP"]
    rr = {label: 5 + i for i, label in enumerate(result_labels)}
    results = {
        "Trials": f"=COUNT({trial_range})",
        "Mean": f"=AVERAGE({trial_range})",
        "Median": f"=MEDIAN({trial_range})",
        "Std Dev": f"=_xlfn.STDEV.S({trial_range})",
        "Minimum": f"=MIN({trial_range})",
        "Maximum": f"=MAX({trial_range})",
        "P5 (5th pctile)": f"=_xlfn.PERCENTILE.INC({trial_range},0.05)",
        "P25": f"=_xlfn.PERCENTILE.INC({trial_range},0.25)",
        "P75": f"=_xlfn.PERCENTILE.INC({trial_range},0.75)",
        "P95 (95th pctile)": f"=_xlfn.PERCENTILE.INC({trial_range},0.95)",
        "Base value / share": f"=B{base_value_row}",
        "CMP": f"=B{cmp_row}",
        "P(Value > CMP)": f"=COUNTIF({trial_range},\">\"&I{rr['CMP']})/I{rr['Trials']}",
        "Mean Upside vs CMP": f"=I{rr['Mean']}/I{rr['CMP']}-1",
    }
    for label in result_labels:
        rr_ = rr[label]
        ws.cell(row=rr_, column=8, value=label)
        if label == "Trials":
            fmt = "0"
        elif label == "Mean Upside vs CMP" or label.startswith("P("):
            fmt = S.PERCENT_FMT
        else:
            fmt = S.PRICE_FMT
        S.write_formula(ws, rr_, 9, results[label], fmt)
    min_row_idx = rr["Minimum"]

    # ---- Simulation trials (the live random draws) ----
    S.style_section(ws, "SIMULATION TRIALS", 21, 1, 5)
    S.style_section(ws, "HISTOGRAM", 21, 8, 2)
    headers = ["Trial", "WACC", "Term. Growth", "FCF Mult.", "Value / Share (Rs)"]
    for i, h in enumerate(headers):
        ws.cell(row=22, column=1 + i, value=h).font = openpyxl.styles.Font(bold=True)
    ws.cell(row=22, column=8, value="Value <= (Rs)").font = openpyxl.styles.Font(bold=True)
    ws.cell(row=22, column=9, value="Frequency").font = openpyxl.styles.Font(bold=True)

    n_bins = 12
    min_cell, max_cell = f"$I${min_row_idx}", f"$I${min_row_idx + 1}"
    for i in range(n_bins):
        rr_ = 23 + i
        S.write_formula(ws, rr_, 8, f"={min_cell}+({max_cell}-{min_cell})/{n_bins}*(ROW()-22)", S.PRICE_FMT)
    freq_cell = ws.cell(row=MC_TRIAL_START_ROW, column=9)
    freq_cell.value = ArrayFormula(
        ref=f"I{MC_TRIAL_START_ROW}:I{MC_TRIAL_START_ROW + n_bins}",
        text=f"=FREQUENCY($E${MC_TRIAL_START_ROW}:$E${MC_TRIAL_START_ROW + N_MC_TRIALS - 1},$H${MC_TRIAL_START_ROW}:$H${MC_TRIAL_START_ROW + n_bins - 1})",
    )
    freq_cell.font = S.formula_font()

    for i in range(N_MC_TRIALS):
        rr_ = MC_TRIAL_START_ROW + i
        wacc_cell_, g_cell_, mult_cell_, val_cell_ = f"B{rr_}", f"C{rr_}", f"D{rr_}", f"E{rr_}"
        ws.cell(row=rr_, column=1, value=f"=ROW()-{MC_TRIAL_START_ROW - 1}").font = S.formula_font()
        ws.cell(row=rr_, column=2,
                value=f"=_xlfn.NORM.INV(RAND(),{wacc_mean_cell},{wacc_sd_cell})").font = S.formula_font()
        ws.cell(row=rr_, column=2).number_format = S.PERCENT_FMT
        ws.cell(row=rr_, column=3,
                value=f"=MIN(_xlfn.NORM.INV(RAND(),{g_mean_cell},{g_sd_cell}),{wacc_cell_}-0.005)").font = S.formula_font()
        ws.cell(row=rr_, column=3).number_format = S.PERCENT_FMT
        ws.cell(row=rr_, column=4,
                value=f"=_xlfn.NORM.INV(RAND(),{mult_mean_cell},{mult_sd_cell})").font = S.formula_font()
        ws.cell(row=rr_, column=4).number_format = "0.00"
        value_formula = (
            f"=(SUMPRODUCT({fcf_range}*{mult_cell_}/(1+{wacc_cell_})^{period_range})"
            f"+({last_fcf_cell}*{mult_cell_}*(1+{g_cell_}))/({wacc_cell_}-{g_cell_})/(1+{wacc_cell_})^{last_period_cell}"
            f"-{net_debt_cell})/{shares_cell}"
        )
        ws.cell(row=rr_, column=5, value=value_formula).font = S.formula_font()
        ws.cell(row=rr_, column=5).number_format = S.PRICE_FMT

    # ---- Histogram chart ----
    chart = BarChart()
    chart.type = "col"
    chart.title = f"Distribution of DCF Value per Share ({N_MC_TRIALS:,} trials)"
    chart.y_axis.title = "Frequency"
    chart.x_axis.title = "Value / share (Rs), upper bin edge"
    chart.style = 10
    data = Reference(ws, min_col=9, max_col=9, min_row=MC_TRIAL_START_ROW, max_row=MC_TRIAL_START_ROW + n_bins)
    cats = Reference(ws, min_col=8, max_col=8, min_row=MC_TRIAL_START_ROW, max_row=MC_TRIAL_START_ROW + n_bins)
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(cats)
    chart.legend = None
    chart.height, chart.width = 10, 20
    ws.add_chart(chart, "K4")

    ws.freeze_panes = "A23"
    return ws


# --------------------------------------------------------------- Dashboard
#
# Chart types/technique replicated here are taken directly from inspecting
# github.com/Nnd1106/anup-engineering-model's own "Graphical Representation"
# sheet (openpyxl, not a guess): clustered BarChart, standard LineChart and
# ScatterChart are its workhorse chart types, and -- notably -- its own
# "Valuation Football Field" chart is a horizontal (barDir='bar') STACKED
# bar chart with overlap=100: an invisible first series holding each
# method's low value, and a solid-navy (#1F4E79) second series holding
# (high - low), which together render as a floating range bar. That exact
# technique, including the #1F4E79 navy used across all of Anup's own chart
# series, is reproduced below. Two things are NOT from Anup's model --
# flagged as deliberate additions, not borrowed style, per this round's
# brief: (1) per-point actual-vs-forecast two-tone coloring on the revenue
# bar chart (Anup's own revenue chart is a single flat color across its
# whole history+estimate range); (2) the sensitivity heatmap itself lives on
# the Sensitivity tab as conditional formatting (a spreadsheet feature, not
# a chart object) -- Anup's model has no equivalent sensitivity grid to
# borrow from, so this is an invention for this round's explicit request.

NAVY = "1F4E79"
LIGHT_BLUE = "9DC3E6"


def _build_dashboard(wb, m: ModelInputs, dcf_refs: dict, comps_refs: dict):
    ws = wb.create_sheet("Graphical Representation")
    ws.sheet_properties.tabColor = "8E1C2F"  # Anup model's own dashboard tab color
    for c, w in zip("ABCDEFGHIJKLMNOP", [2] + [12] * 15):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- Graphical Representation", 1, 12)

    is_ws, comps_ws, dcf_ws = wb["Income Statement"], wb["Comps"], wb["DCF"]
    last_col_idx = openpyxl.utils.column_index_from_string(m.all_cols[-1])

    # ---- Chart 1: Revenue (actual vs. forecast) with EBITDA margin % overlay ----
    # Both data refs span ONE row across several columns (one line-item's
    # values across years) -- from_rows=True tells openpyxl to treat that
    # single row as one series of 7 points, not 7 one-point series (its
    # default orientation, from_rows=False, reads series out of columns).
    bar = BarChart()
    bar.title = "Revenue Trend -- Actuals vs. Forecast (Rs crore)"
    bar.y_axis.title = "Revenue (Rs cr)"
    bar.style = 10
    data = Reference(is_ws, min_col=3, max_col=last_col_idx, min_row=IS_ROWS["revenue"])
    cats = Reference(is_ws, min_col=3, max_col=last_col_idx, min_row=5)
    bar.add_data(data, titles_from_data=False, from_rows=True)
    bar.set_categories(cats)
    series = bar.series[0]
    series.tx = None
    dpts = []
    for i in range(len(m.all_cols)):
        color = NAVY if i < len(m.hist_cols) else LIGHT_BLUE
        dpts.append(DataPoint(idx=i, spPr=GraphicalProperties(solidFill=color)))
    series.dPt = dpts
    series.graphicalProperties = GraphicalProperties(solidFill=LIGHT_BLUE)

    bar.height, bar.width = 9, 18
    ws.add_chart(bar, "B4")

    # EBITDA margin % as its own line chart -- openpyxl 3.1's ChartBase.__add__
    # only combines two charts of the identical class, so a true one-plot
    # Bar+Line combo isn't available here; two adjacent charts cover the
    # brief's "revenue AND margin trend charts" requirement just as well.
    line = LineChart()
    line.title = "EBITDA Margin Trend -- Actuals vs. Forecast (%)"
    line.y_axis.title = "EBITDA margin %"
    line.y_axis.numFmt = "0.0%"
    margin_data = Reference(is_ws, min_col=3, max_col=last_col_idx, min_row=IS_ROWS["margin_memo"])
    line.add_data(margin_data, titles_from_data=False, from_rows=True)
    line.set_categories(cats)
    line.series[0].tx = None
    line.series[0].graphicalProperties = GraphicalProperties(ln=openpyxl.drawing.line.LineProperties(solidFill="C00000", w=20000))
    line.height, line.width = 9, 18
    ws.add_chart(line, "K4")

    # ---- Chart 2: Peer multiples comparison (P/E, ROE) ----
    if m.peer_comps:
        last_peer_row = 4 + len(m.peer_comps)
        peer_bar = BarChart()
        peer_bar.type = "col"
        peer_bar.title = "Peer P/E Comparison"
        peer_bar.style = 10
        pe_data = Reference(comps_ws, min_col=3, max_col=3, min_row=4, max_row=last_peer_row)
        peer_cats = Reference(comps_ws, min_col=2, max_col=2, min_row=5, max_row=last_peer_row)
        peer_bar.add_data(pe_data, titles_from_data=True)
        peer_bar.set_categories(peer_cats)
        peer_bar.series[0].graphicalProperties = GraphicalProperties(solidFill=NAVY)
        peer_bar.height, peer_bar.width = 9, 14
        ws.add_chart(peer_bar, "B22")

    # ---- Chart 3: Valuation football field (DCF vs Comps range) ----
    S.write_label(ws, 3, 11, "(helper data for football-field chart below)", bold=False)
    ws.cell(row=3, column=11).font = S.placeholder_note_font()
    S.write_label(ws, 4, 11, "Method"); S.write_label(ws, 4, 12, "Low"); S.write_label(ws, 4, 13, "High")
    ws.cell(row=5, column=11, value="DCF (Gordon vs Exit Mult.)")
    S.write_formula(ws, 5, 12, f"=MIN(DCF!D{dcf_refs['per_share_row']},DCF!E{dcf_refs['per_share_row']})", S.PRICE_FMT, cross_sheet=True)
    S.write_formula(ws, 5, 13, f"=MAX(DCF!D{dcf_refs['per_share_row']},DCF!E{dcf_refs['per_share_row']})", S.PRICE_FMT, cross_sheet=True)
    ws.cell(row=6, column=11, value="Comps (P/E vs EV/EBITDA)")
    S.write_formula(ws, 6, 12, f"=Comps!C{comps_refs['comps_range_row']}", S.PRICE_FMT, cross_sheet=True)
    S.write_formula(ws, 6, 13, f"=Comps!E{comps_refs['comps_range_row']}", S.PRICE_FMT, cross_sheet=True)
    S.write_formula(ws, 5, 14, "=M5-L5", S.PRICE_FMT)
    S.write_formula(ws, 6, 14, "=M6-L6", S.PRICE_FMT)

    ff = BarChart()
    ff.type = "bar"
    ff.grouping = "stacked"
    ff.overlap = 100
    ff.title = "Valuation Football Field (Rs per share)"
    ff.style = 10
    low_ref = Reference(ws, min_col=12, max_col=12, min_row=5, max_row=6)
    range_ref = Reference(ws, min_col=14, max_col=14, min_row=5, max_row=6)
    cats_ref = Reference(ws, min_col=11, max_col=11, min_row=5, max_row=6)
    ff.add_data(low_ref, titles_from_data=False)
    ff.add_data(range_ref, titles_from_data=False)
    ff.set_categories(cats_ref)
    ff.series[0].graphicalProperties = GraphicalProperties(noFill=True)
    ff.series[1].graphicalProperties = GraphicalProperties(solidFill=NAVY)
    ff.height, ff.width = 7, 14
    ws.add_chart(ff, "H22")

    # ---- Chart 4: EV/EBITDA vs EBITDA margin (subject, every hist+proj year) ----
    # screener.in's free ratios panel doesn't publish peer EV/EBITDA (see the
    # Comps tab's own note on this), so a peer-scatter version of this chart
    # is built on data that is, in practice, always missing -- it never
    # rendered. Built instead from the subject's own numbers, which this
    # model already has for every year: EV_y = (current price x shares,
    # held constant -- this model treats both as a single current snapshot
    # everywhere else too, e.g. the DCF's own "implied upside vs. current
    # price") + that year's own Borrowings - Cash (so net debt still moves
    # with the actual balance sheet), over that year's own EBITDA. Plotted
    # against EBITDA margin % (already computed for every column, row
    # IS_ROWS['margin_memo']) across the same hist/forecast split as every
    # other chart on this tab. Placed in far-right columns well below every
    # chart's footprint (not tucked under the chart it feeds, same reason
    # the football-field and DCF-scenario helper blocks above sit clear of
    # their own charts) -- a chart's data source can live anywhere on the
    # sheet, so this doesn't need to be anywhere near where "scatter" floats.
    ev_row0 = 134
    ws.cell(row=ev_row0, column=11, value="(helper data for EV/EBITDA vs. EBITDA margin chart)").font = S.placeholder_note_font()
    ev_ebitda_row = ev_row0 + 1
    ws.cell(row=ev_ebitda_row, column=11, value="EV/EBITDA (x)")
    for i, col in enumerate(m.all_cols):
        S.write_formula(
            ws, ev_ebitda_row, 12 + i,
            f"=(DCF!$D${dcf_refs['current_price_row']}*DCF!$D${dcf_refs['shares_row']}"
            f"+'Balance Sheet'!{col}{BS_ROWS['borrowings']}-'Balance Sheet'!{col}{BS_ROWS['cash']})"
            f"/'Income Statement'!{col}{IS_ROWS['ebitda']}",
            S.MULTIPLE_FMT, cross_sheet=True,
        )
    scatter = ScatterChart()
    scatter.title = "EV/EBITDA vs. EBITDA Margin -- Actuals vs. Forecast"
    xvalues = Reference(is_ws, min_col=3, max_col=last_col_idx, min_row=IS_ROWS["margin_memo"])
    yvalues = Reference(ws, min_col=12, max_col=11 + len(m.all_cols), min_row=ev_ebitda_row)
    s = Series(yvalues, xvalues, title=m.company_name)
    s.marker.symbol = "circle"
    s.graphicalProperties.line.noFill = True
    dpts4 = []
    for i in range(len(m.all_cols)):
        color = NAVY if i < len(m.hist_cols) else "BF8F00"
        dpts4.append(DataPoint(idx=i, spPr=GraphicalProperties(solidFill=color)))
    s.dPt = dpts4
    scatter.series.append(s)
    scatter.x_axis.title = "EBITDA margin %"
    scatter.x_axis.numFmt = "0.0%"
    scatter.y_axis.title = "EV/EBITDA (x)"
    scatter.height, scatter.width = 8, 14
    ws.add_chart(scatter, "B40")

    # ---- Chart 5: Revenue growth YoY (actuals vs. forecast) ----
    growth_bar = BarChart()
    growth_bar.title = "Revenue Growth YoY -- Actuals vs. Forecast (%)"
    growth_bar.y_axis.numFmt = "0.0%"
    growth_bar.style = 10
    growth_data = Reference(is_ws, min_col=3, max_col=last_col_idx, min_row=IS_ROWS["growth_memo"])
    growth_bar.add_data(growth_data, titles_from_data=False, from_rows=True)
    growth_bar.set_categories(cats)
    growth_bar.series[0].tx = None
    gdpts = [DataPoint(idx=i, spPr=GraphicalProperties(solidFill=NAVY if i < len(m.hist_cols) else LIGHT_BLUE))
             for i in range(len(m.all_cols))]
    growth_bar.series[0].dPt = gdpts
    growth_bar.height, growth_bar.width = 9, 18
    ws.add_chart(growth_bar, "B58")

    # ---- Chart 6: PAT trend (actuals vs. forecast) ----
    pat_bar = BarChart()
    pat_bar.title = "PAT Trend -- Actuals vs. Forecast (Rs crore)"
    pat_bar.y_axis.title = "PAT (Rs cr)"
    pat_bar.style = 10
    pat_data = Reference(is_ws, min_col=3, max_col=last_col_idx, min_row=IS_ROWS["pat"])
    pat_bar.add_data(pat_data, titles_from_data=False, from_rows=True)
    pat_bar.set_categories(cats)
    pat_bar.series[0].tx = None
    pdpts = [DataPoint(idx=i, spPr=GraphicalProperties(solidFill=NAVY if i < len(m.hist_cols) else LIGHT_BLUE))
             for i in range(len(m.all_cols))]
    pat_bar.series[0].dPt = pdpts
    pat_bar.height, pat_bar.width = 9, 18
    ws.add_chart(pat_bar, "K58")

    # ---- Helper block: ROE/ROCE and working-capital days, every year ----
    # Computed fresh here (not read off any other tab) via plain accounting
    # identities -- ROE = PAT / Total equity, ROCE = EBIT / (Total equity +
    # Borrowings), DSO/DPO/Inventory days = that balance / revenue * 365.
    # For projected years this reproduces the Assumptions-tab DSO/DPO/
    # Inventory-Days *inputs* exactly (since that's how the projected
    # Balance Sheet was itself built) -- the real new information is in the
    # historical columns, where these are genuine derived-from-actuals
    # metrics, not assumptions.
    helper_row0 = 76
    ws.cell(row=helper_row0, column=2, value="(helper data for the charts below)").font = S.placeholder_note_font()
    metric_rows = {"roe": helper_row0 + 1, "roce": helper_row0 + 2, "dso": helper_row0 + 3,
                   "dpo": helper_row0 + 4, "invdays": helper_row0 + 5}
    ws.cell(row=metric_rows["roe"], column=2, value="ROE %")
    ws.cell(row=metric_rows["roce"], column=2, value="ROCE %")
    ws.cell(row=metric_rows["dso"], column=2, value="DSO (days)")
    ws.cell(row=metric_rows["dpo"], column=2, value="DPO (days)")
    ws.cell(row=metric_rows["invdays"], column=2, value="Inventory Days")
    for col in m.all_cols:
        S.write_formula(ws, metric_rows["roe"], ws[f"{col}1"].column,
                         f"='Income Statement'!{col}{IS_ROWS['pat']}/'Balance Sheet'!{col}{BS_ROWS['total_equity']}",
                         S.PERCENT_FMT, cross_sheet=True)
        S.write_formula(ws, metric_rows["roce"], ws[f"{col}1"].column,
                         f"='Income Statement'!{col}{IS_ROWS['ebit']}/('Balance Sheet'!{col}{BS_ROWS['total_equity']}+'Balance Sheet'!{col}{BS_ROWS['borrowings']})",
                         S.PERCENT_FMT, cross_sheet=True)
        S.write_formula(ws, metric_rows["dso"], ws[f"{col}1"].column,
                         f"='Balance Sheet'!{col}{BS_ROWS['trade_receivables']}/'Income Statement'!{col}{IS_ROWS['revenue']}*365",
                         "0.0", cross_sheet=True)
        S.write_formula(ws, metric_rows["dpo"], ws[f"{col}1"].column,
                         f"='Balance Sheet'!{col}{BS_ROWS['trade_payables']}/'Income Statement'!{col}{IS_ROWS['revenue']}*365",
                         "0.0", cross_sheet=True)
        S.write_formula(ws, metric_rows["invdays"], ws[f"{col}1"].column,
                         f"='Balance Sheet'!{col}{BS_ROWS['inventories']}/'Income Statement'!{col}{IS_ROWS['revenue']}*365",
                         "0.0", cross_sheet=True)

    # ---- Chart 7: Return ratios trend (ROE & ROCE) ----
    ret_line = LineChart()
    ret_line.title = "Return Ratios Trend -- ROE & ROCE (%)"
    ret_line.y_axis.numFmt = "0.0%"
    roe_ref = Reference(ws, min_col=3, max_col=last_col_idx, min_row=metric_rows["roe"])
    roce_ref = Reference(ws, min_col=3, max_col=last_col_idx, min_row=metric_rows["roce"])
    ret_line.add_data(roe_ref, titles_from_data=False, from_rows=True)
    ret_line.add_data(roce_ref, titles_from_data=False, from_rows=True)
    ret_line.set_categories(cats)
    ret_line.series[0].tx = SeriesLabel(v="ROE %")
    ret_line.series[1].tx = SeriesLabel(v="ROCE %")
    ret_line.series[0].graphicalProperties = GraphicalProperties(ln=openpyxl.drawing.line.LineProperties(solidFill=NAVY, w=20000))
    ret_line.series[1].graphicalProperties = GraphicalProperties(ln=openpyxl.drawing.line.LineProperties(solidFill="BF8F00", w=20000))
    ret_line.height, ret_line.width = 9, 18
    ws.add_chart(ret_line, "B78")

    # ---- Chart 8: Working-capital days trend (DSO, DPO, Inventory Days) ----
    wc_line = LineChart()
    wc_line.title = "Working Capital Days Trend"
    dso_ref = Reference(ws, min_col=3, max_col=last_col_idx, min_row=metric_rows["dso"])
    dpo_ref = Reference(ws, min_col=3, max_col=last_col_idx, min_row=metric_rows["dpo"])
    inv_ref = Reference(ws, min_col=3, max_col=last_col_idx, min_row=metric_rows["invdays"])
    wc_line.add_data(dso_ref, titles_from_data=False, from_rows=True)
    wc_line.add_data(dpo_ref, titles_from_data=False, from_rows=True)
    wc_line.add_data(inv_ref, titles_from_data=False, from_rows=True)
    wc_line.set_categories(cats)
    wc_line.series[0].tx = SeriesLabel(v="DSO")
    wc_line.series[1].tx = SeriesLabel(v="DPO")
    wc_line.series[2].tx = SeriesLabel(v="Inventory Days")
    wc_line.series[0].graphicalProperties = GraphicalProperties(ln=openpyxl.drawing.line.LineProperties(solidFill=NAVY, w=20000))
    wc_line.series[1].graphicalProperties = GraphicalProperties(ln=openpyxl.drawing.line.LineProperties(solidFill="BF8F00", w=20000))
    wc_line.series[2].graphicalProperties = GraphicalProperties(ln=openpyxl.drawing.line.LineProperties(solidFill="375623", w=20000))
    wc_line.height, wc_line.width = 9, 18
    ws.add_chart(wc_line, "K78")

    # ---- Chart 9: Peer ROE vs ROCE comparison (if peer data available) ----
    if m.peer_comps:
        last_peer_row = 4 + len(m.peer_comps)
        peer_ret_bar = BarChart()
        peer_ret_bar.type = "col"
        peer_ret_bar.title = "Peer ROE vs. ROCE Comparison"
        peer_ret_bar.y_axis.numFmt = "0.0%"
        peer_ret_bar.style = 10
        roe_data = Reference(comps_ws, min_col=4, max_col=4, min_row=4, max_row=last_peer_row)
        roce_data = Reference(comps_ws, min_col=5, max_col=5, min_row=4, max_row=last_peer_row)
        peer_ret_bar.add_data(roe_data, titles_from_data=True)
        peer_ret_bar.add_data(roce_data, titles_from_data=True)
        peer_ret_bar.set_categories(Reference(comps_ws, min_col=2, max_col=2, min_row=5, max_row=last_peer_row))
        peer_ret_bar.series[0].graphicalProperties = GraphicalProperties(solidFill=NAVY)
        peer_ret_bar.series[1].graphicalProperties = GraphicalProperties(solidFill="BF8F00")
        peer_ret_bar.height, peer_ret_bar.width = 9, 14
        ws.add_chart(peer_ret_bar, "B98")

    # ---- Chart 10: DCF scenario (Bull / Base / Bear implied value/share) ----
    # Reuses the Sensitivity tab's own WACC x terminal-growth grid (always
    # built at row0=4, so these cell refs are structurally fixed) --
    # Bull = lowest WACC + highest g (top-right), Bear = highest WACC +
    # lowest g (bottom-left), Base = the unchanged-assumptions center cell.
    scen_row0 = 96
    ws.cell(row=scen_row0, column=11, value="(helper data for DCF scenario chart)").font = S.placeholder_note_font()
    ws.cell(row=scen_row0 + 1, column=11, value="Scenario")
    ws.cell(row=scen_row0 + 1, column=12, value="Value/share (Rs)")
    scenarios = [("Bear", "=Sensitivity!C10"), ("Base", "=Sensitivity!E8"), ("Bull", "=Sensitivity!G6")]
    for i, (name, formula) in enumerate(scenarios):
        rr_ = scen_row0 + 2 + i
        ws.cell(row=rr_, column=11, value=name)
        S.write_formula(ws, rr_, 12, formula, S.PRICE_FMT, cross_sheet=True)
    scen_bar = BarChart()
    scen_bar.title = "DCF Scenario Analysis -- Bear / Base / Bull (Rs per share)"
    scen_bar.style = 10
    scen_data = Reference(ws, min_col=12, max_col=12, min_row=scen_row0 + 2, max_row=scen_row0 + 4)
    scen_cats = Reference(ws, min_col=11, max_col=11, min_row=scen_row0 + 2, max_row=scen_row0 + 4)
    scen_bar.add_data(scen_data, titles_from_data=False)
    scen_bar.set_categories(scen_cats)
    scen_bar.series[0].graphicalProperties = GraphicalProperties(solidFill=NAVY)
    dpts3 = [DataPoint(idx=0, spPr=GraphicalProperties(solidFill="C00000")),
             DataPoint(idx=1, spPr=GraphicalProperties(solidFill=NAVY)),
             DataPoint(idx=2, spPr=GraphicalProperties(solidFill="375623"))]
    scen_bar.series[0].dPt = dpts3
    scen_bar.height, scen_bar.width = 9, 14
    ws.add_chart(scen_bar, "K98")

    # ---- Chart 11: EPS trend (actuals vs. forecast) ----
    # PAT per share, every hist+proj column -- shares held at the single
    # current count used throughout this model (DCF/Comps do the same, no
    # dilution modeled), so this is purely PAT's own trend re-based to a
    # per-share figure, not an independent EPS projection.
    eps_row0 = 116
    ws.cell(row=eps_row0, column=11, value="(helper data for EPS trend chart)").font = S.placeholder_note_font()
    eps_row = eps_row0 + 1
    ws.cell(row=eps_row, column=11, value="EPS (Rs)")
    for i, col in enumerate(m.all_cols):
        S.write_formula(
            ws, eps_row, 12 + i,
            f"='Income Statement'!{col}{IS_ROWS['pat']}/DCF!$D${dcf_refs['shares_row']}",
            S.PRICE_FMT, cross_sheet=True,
        )
    eps_line = LineChart()
    eps_line.title = "EPS Trend -- Actuals vs. Forecast (Rs/share)"
    eps_line.y_axis.title = "EPS (Rs)"
    eps_data = Reference(ws, min_col=12, max_col=11 + len(m.all_cols), min_row=eps_row)
    eps_line.add_data(eps_data, titles_from_data=False, from_rows=True)
    eps_line.set_categories(cats)
    eps_line.series[0].tx = None
    eps_line.series[0].graphicalProperties = GraphicalProperties(ln=openpyxl.drawing.line.LineProperties(solidFill=NAVY, w=20000))
    eps_line.height, eps_line.width = 9, 18
    ws.add_chart(eps_line, "B118")

    row = 136
    ws.cell(row=row, column=2, value="Style notes").font = openpyxl.styles.Font(bold=True)
    notes = [
        "Chart types (clustered bar, line, scatter) and the football-field technique (stacked horizontal bar: invisible 'low' series + solid-navy '#1F4E79' range series, overlap=100) are taken directly from github.com/Nnd1106/anup-engineering-model's own 'Graphical Representation' sheet.",
        "The navy #1F4E79 used throughout matches that model's own chart color.",
        "Two-tone actual-vs-forecast bar coloring, the ROE/ROCE, working-capital-days and EPS trend charts, the EV/EBITDA-vs-margin scatter, the DCF scenario chart and the sensitivity conditional-formatting heatmap (on the Sensitivity tab) are additions for this round's brief -- Anup's own model does not have equivalents for all of these to borrow from.",
    ]
    for i, n in enumerate(notes):
        ws.cell(row=row + 1 + i, column=2, value=n).font = S.placeholder_note_font()
        ws.merge_cells(start_row=row + 1 + i, start_column=2, end_row=row + 1 + i, end_column=12)
    return ws


# ----------------------------------------------------------- Risk Analysis

def _build_risk_analysis(wb, m: ModelInputs):
    """VaR and Expected Shortfall, computed live (real Excel formulas) from
    a genuine historical daily-return series -- not a guessed volatility
    assumption. The daily closes themselves are the one hardcoded input
    here (sourced from Yahoo Finance's free, keyless chart API, same
    convention as every other externally-sourced anchor in this workbook:
    blue/input font, never fabricated); every statistic below them --
    volatility, both VaR methods, Expected Shortfall -- is a live formula
    over that input column, so re-running the build with a fresher price
    history recalculates everything downstream automatically.

    Two VaR methods are shown side by side, deliberately not reconciled to
    one number: historical simulation (a straight percentile of the real
    return series -- no distributional assumption, but only as good as the
    sample) and parametric/Normal (mean + z * stdev -- smooth, but assumes
    returns are Normal, which equity returns famously are not in the
    tails). Expected Shortfall is computed historically only (the average
    of the actual returns beyond the historical VaR cutoff) -- the
    closed-form Normal ES needs the standard Normal density function,
    which would be one more assumption stacked on an already-approximate
    parametric number, for a tab whose whole point is being honest about
    what is estimated vs. what is real data."""
    ws = wb.create_sheet("Risk Analysis")
    for c, w in zip("ABCDE", [2, 40, 18, 14, 14]):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- Risk Analysis (VaR & Expected Shortfall)", 1, 4)
    ws.cell(row=2, column=2,
            value="1-day Value-at-Risk and Expected Shortfall for the listed equity itself, from its own daily "
                  "closing-price history (Yahoo Finance, free, no API key) -- not a bespoke commodity/FX risk "
                  "sheet, since that would need a different set of exposures for every company this pipeline "
                  "runs against.").font = S.placeholder_note_font()

    ps = m.price_series
    if ps is None or len(ps.closes) < 30:
        row = 4
        S.style_section(ws, "DATA UNAVAILABLE", row, 2, 4)
        row += 1
        ws.cell(row=row, column=2,
                value="Could not fetch a usable daily closing-price history for this stock from Yahoo Finance. "
                      "The most common cause is a ticker mismatch: screener.in's own slug can still point at an "
                      "NSE symbol a corporate action (a demerger, a renaming) has since retired, and Yahoo then "
                      "has no data under that exact symbol. VaR and Expected Shortfall need a real historical "
                      "return series and are never estimated from a guessed volatility number -- this tab is "
                      "left as a documented gap instead.").font = openpyxl.styles.Font(size=10)
        ws.merge_cells(start_row=row, start_column=2, end_row=row + 2, end_column=5)
        return ws

    row = 4
    S.style_section(ws, "MARKET DATA (Yahoo Finance, free, no API key)", row, 2, 4)
    row += 1
    S.write_label(ws, row, 2, "Ticker")
    S.write_input(ws, row, 3, ps.symbol)
    row += 1
    S.write_label(ws, row, 2, "As of (latest close)")
    S.write_input(ws, row, 3, ps.as_of, "dd mmm yyyy")
    row += 1
    S.write_label(ws, row, 2, "Latest close (Rs) -- used as \"current price\" throughout this workbook", bold=True)
    S.write_input(ws, row, 3, round(ps.latest_close, 2), S.PRICE_FMT, bold=True)
    row += 1
    S.write_label(ws, row, 2, "Trading days in sample")
    S.write_input(ws, row, 3, len(ps.closes))
    row += 2

    S.style_section(ws, "DAILY RETURN HISTORY (hardcoded inputs -- Yahoo Finance daily closes)", row, 2, 4)
    row += 1
    S.write_label(ws, row, 2, "Date", bold=True)
    S.write_label(ws, row, 3, "Close (Rs)", bold=True)
    S.write_label(ws, row, 4, "Daily log return", bold=True)
    row += 1
    data_row0 = row
    for i, (d, c) in enumerate(zip(ps.dates, ps.closes)):
        S.write_input(ws, row, 2, d, "dd-mmm-yyyy")
        S.write_input(ws, row, 3, round(c, 2), S.PRICE_FMT)
        if i > 0:
            S.write_formula(ws, row, 4, f"=LN(C{row}/C{row - 1})", "0.00%")
        row += 1
    data_rowN = row - 1
    ret_range = f"D{data_row0 + 1}:D{data_rowN}"  # first row has no prior close -> no return
    row += 1

    S.style_section(ws, "VOLATILITY & RISK METRICS", row, 2, 4)
    row += 1
    S.write_label(ws, row, 2, "Mean daily log return")
    S.write_formula(ws, row, 3, f"=AVERAGE({ret_range})", "0.000%")
    mean_row = row
    row += 1
    S.write_label(ws, row, 2, "Daily volatility (stdev of daily log returns)")
    S.write_formula(ws, row, 3, f"=STDEV.S({ret_range})", "0.000%")
    vol_row = row
    row += 1
    S.write_label(ws, row, 2, "Annualized volatility (daily stdev x SQRT(252))", bold=True)
    S.write_formula(ws, row, 3, f"=C{vol_row}*SQRT(252)", S.PERCENT_FMT, bold=True)
    row += 2

    S.write_label(ws, row, 2, "1-day Historical VaR, 95% confidence (% of position)")
    p95_row = row
    S.write_formula(ws, row, 3, f"=-PERCENTILE.INC({ret_range},0.05)", S.PERCENT_FMT)
    row += 1
    S.write_label(ws, row, 2, "1-day Historical VaR, 95% -- Rs loss per Rs 1 crore invested")
    S.write_formula(ws, row, 3, f"=C{p95_row}*10000000", S.ACCOUNTING_FMT)
    row += 1
    S.write_label(ws, row, 2, "1-day Historical Expected Shortfall (CVaR), 95%")
    es95_row = row
    S.write_formula(ws, row, 3, f"=-AVERAGEIF({ret_range},\"<=\"&(-C{p95_row}))", S.PERCENT_FMT)
    row += 1
    S.write_label(ws, row, 2, "1-day Historical Expected Shortfall, 95% -- Rs loss per Rs 1 crore invested")
    S.write_formula(ws, row, 3, f"=C{es95_row}*10000000", S.ACCOUNTING_FMT)
    row += 2

    S.write_label(ws, row, 2, "1-day Historical VaR, 99% confidence (% of position)")
    p99_row = row
    S.write_formula(ws, row, 3, f"=-PERCENTILE.INC({ret_range},0.01)", S.PERCENT_FMT)
    row += 1
    S.write_label(ws, row, 2, "1-day Historical VaR, 99% -- Rs loss per Rs 1 crore invested")
    S.write_formula(ws, row, 3, f"=C{p99_row}*10000000", S.ACCOUNTING_FMT)
    row += 1
    S.write_label(ws, row, 2, "1-day Historical Expected Shortfall (CVaR), 99%")
    es99_row = row
    S.write_formula(ws, row, 3, f"=-AVERAGEIF({ret_range},\"<=\"&(-C{p99_row}))", S.PERCENT_FMT)
    row += 1
    S.write_label(ws, row, 2, "1-day Historical Expected Shortfall, 99% -- Rs loss per Rs 1 crore invested")
    S.write_formula(ws, row, 3, f"=C{es99_row}*10000000", S.ACCOUNTING_FMT)
    row += 2

    S.write_label(ws, row, 2, "1-day Parametric (Normal) VaR, 95% confidence", bold=True)
    pvar95_row = row
    S.write_formula(ws, row, 3, f"=-(C{mean_row}+NORM.S.INV(0.05)*C{vol_row})", S.PERCENT_FMT, bold=True)
    row += 1
    S.write_label(ws, row, 2, "1-day Parametric (Normal) VaR, 99% confidence", bold=True)
    pvar99_row = row
    S.write_formula(ws, row, 3, f"=-(C{mean_row}+NORM.S.INV(0.01)*C{vol_row})", S.PERCENT_FMT, bold=True)
    row += 2

    var_chart_row0 = row
    ws.cell(row=var_chart_row0, column=2, value="(helper data for the VaR comparison chart)").font = S.placeholder_note_font()
    ws.cell(row=var_chart_row0 + 1, column=2, value="Method")
    ws.cell(row=var_chart_row0 + 1, column=3, value="VaR 95%")
    ws.cell(row=var_chart_row0 + 1, column=4, value="VaR 99%")
    ws.cell(row=var_chart_row0 + 2, column=2, value="Historical")
    ws.cell(row=var_chart_row0 + 2, column=3, value=f"=C{p95_row}")
    ws.cell(row=var_chart_row0 + 2, column=4, value=f"=C{p99_row}")
    ws.cell(row=var_chart_row0 + 3, column=2, value="Parametric (Normal)")
    ws.cell(row=var_chart_row0 + 3, column=3, value=f"=C{pvar95_row}")
    ws.cell(row=var_chart_row0 + 3, column=4, value=f"=C{pvar99_row}")
    var_chart = BarChart()
    var_chart.type = "col"
    var_chart.title = "1-Day VaR -- Historical vs. Parametric (% of position)"
    var_chart.y_axis.numFmt = "0.00%"
    var_chart.style = 10
    var_data = Reference(ws, min_col=3, max_col=4, min_row=var_chart_row0 + 1, max_row=var_chart_row0 + 3)
    var_cats = Reference(ws, min_col=2, max_col=2, min_row=var_chart_row0 + 2, max_row=var_chart_row0 + 3)
    var_chart.add_data(var_data, titles_from_data=True)
    var_chart.set_categories(var_cats)
    var_chart.series[0].graphicalProperties = GraphicalProperties(solidFill=NAVY)
    var_chart.series[1].graphicalProperties = GraphicalProperties(solidFill="C00000")
    var_chart.height, var_chart.width = 8, 14
    ws.add_chart(var_chart, f"B{var_chart_row0 + 6}")
    row = var_chart_row0 + 22

    S.style_section(ws, "METHODOLOGY NOTE", row, 2, 4)
    row += 1
    notes = [
        "Historical simulation: each VaR is a straight percentile of the actual daily log-return series above "
        "(PERCENTILE.INC) -- no assumption about the shape of the return distribution, but only as reliable as "
        "the sample window itself (roughly the last 2 years of trading, or fewer if the stock listed more "
        "recently). Expected Shortfall is the average of the actual returns at or beyond that percentile -- the "
        "average size of a loss given that the VaR threshold was already breached.",
        "Parametric (Normal): VaR = -(mean + z * stdev), z from NORM.S.INV at the given confidence -- a smooth, "
        "closed-form estimate, but it assumes daily returns are Normally distributed, which real equity returns "
        "are not (fatter tails, occasional large moves) -- shown alongside the historical figures as a check, "
        "not a replacement.",
        "All figures are 1-day, not scaled to a longer holding period (a common but assumption-heavy extra step "
        "-- the sqrt(time) scaling only holds under i.i.d. Normal returns, the same assumption the parametric "
        "method above already flags as imperfect).",
    ]
    for n in notes:
        ws.cell(row=row, column=2, value=n).font = S.placeholder_note_font()
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
        row += 1
    return ws


# ----------------------------------------------------------------- Watermark

def _apply_watermark(wb, m: ModelInputs):
    """Best-effort provenance/anti-copying measures -- the user's own
    request was explicitly conditional ("if it is possible"), so this
    sticks to what openpyxl can do natively and robustly (no new
    dependency like Pillow, nothing that risks breaking the build for a
    nice-to-have): (1) workbook core properties naming the real author,
    which travel with the file wherever it's copied and show up in
    Office's own File > Info panel; (2) a printed footer with a copyright
    line on every tab; (3) a faint, rotated "NIRANJAN DESAI" watermark
    text in the corner of the Home tab itself, visible on screen, not just
    on paper."""
    wb.properties.creator = "Niranjan Desai"
    wb.properties.lastModifiedBy = "Niranjan Desai"
    wb.properties.title = f"{m.company_name} -- Financial Model & Equity Valuation"
    wb.properties.subject = "Equity research financial model"
    wb.properties.description = (
        f"Prepared by Niranjan Desai. Automated, deterministic financial model for {m.company_name}. "
        f"(c) Niranjan Desai -- unauthorized redistribution without attribution is not permitted."
    )
    for ws in wb.worksheets:
        ws.oddFooter.center.text = "(c) Niranjan Desai -- Confidential, prepared via an automated pipeline"
        ws.oddFooter.center.size = 8

    home = wb["Home"]
    wm_cell = home.cell(row=1, column=10, value="NIRANJAN DESAI")
    wm_cell.font = openpyxl.styles.Font(size=28, bold=True, color="F2F2F2")
    wm_cell.alignment = openpyxl.styles.Alignment(textRotation=135, horizontal="center", vertical="center")


# --------------------------------------------------------------- Entry point

def build_financial_model(
    company_name: str,
    latest_fy: int,
    financials: dict,
    out_path: Path,
    shares_outstanding_cr: float | None = None,
    current_price: float | None = None,
    peer_comps: list | None = None,
    margin_pressure_flagged: bool = False,
    hist_years: list | None = None,
    financials_series: dict | None = None,
    quarterly: dict | None = None,
    report_sources: list | None = None,
    screener_url: str | None = None,
    price_series=None,
) -> Path:
    """Builds the full linked model + DCF + comps + sensitivity + dashboard
    workbook and saves it to out_path. Every number in it is either a
    hardcoded (blue) input seeded from model_data.extract_financials() /
    historical.fetch_historical_series() / fetch_ratios(), or a genuine
    openpyxl formula string -- no AI model of any kind runs as part of
    building this file.

    hist_years/financials_series (from historical.py) drive how many
    historical columns the model gets -- as few as 1 (a single filing, the
    legacy single-report path) up to 6 (3 merged annual reports). Callers
    that don't have the multi-year series yet can omit both and the model
    falls back to exactly the 2 years already in `financials`' own
    (current, prior) pairs, same as before this was added."""
    if not hist_years or not financials_series:
        hist_years = [latest_fy - 1, latest_fy]
        financials_series = {
            stmt: {key: {hist_years[0]: pair[1], hist_years[1]: pair[0]}
                   for key, pair in financials.get(stmt, {}).items()
                   if isinstance(pair, tuple) and len(pair) == 2}
            for stmt in ("Profit and Loss", "Balance Sheet")
        }
    hist_cols, proj_cols, all_cols = _compute_cols(len(hist_years))

    m = ModelInputs(
        company_name=company_name, latest_fy=latest_fy, financials=financials,
        shares_outstanding_cr=shares_outstanding_cr, current_price=current_price,
        peer_comps=peer_comps or [], margin_pressure_flagged=margin_pressure_flagged,
        hist_years=hist_years, financials_series=financials_series, quarterly=quarterly,
        hist_cols=hist_cols, proj_cols=proj_cols, all_cols=all_cols,
        report_sources=report_sources or [], screener_url=screener_url, price_series=price_series,
    )
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    sheet_order = ["Assumptions", "Income Statement", "Balance Sheet", "Cash Flow",
                   "DCF", "Comps", "Sensitivity", "Monte Carlo", "Graphical Representation", "Risk Analysis"]
    _build_home(wb, m, sheet_order)
    _build_assumptions(wb, m)
    _build_income_statement(wb, m)
    _build_balance_sheet(wb, m)
    _build_cash_flow(wb, m)
    _, dcf_refs = _build_dcf(wb, m)
    _, comps_refs = _build_comps(wb, m, dcf_refs)
    _build_sensitivity(wb, m, dcf_refs)
    _build_monte_carlo(wb, m, dcf_refs)
    _build_dashboard(wb, m, dcf_refs, comps_refs)
    _build_risk_analysis(wb, m)
    _apply_watermark(wb, m)

    wb.active = 0
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path
