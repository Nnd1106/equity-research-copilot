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
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference, Series
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.data_source import NumDataSource, NumRef
from openpyxl.utils import get_column_letter

from . import model_styles as S

HIST_COLS = ["C", "D"]           # FY-1 A, FY A
PROJ_COLS = ["E", "F", "G", "H", "I"]  # Y1E..Y5E
ALL_COLS = HIST_COLS + PROJ_COLS
N_PROJ = len(PROJ_COLS)


def _col(i: int) -> str:
    return get_column_letter(i)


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
    latest_fy: int  # e.g. 2026 -> historical cols are FY2025A, FY2026A
    financials: dict  # from model_data.extract_financials()
    shares_outstanding_cr: float | None = None   # crore of shares
    current_price: float | None = None            # Rs
    peer_comps: list = field(default_factory=list)  # [{"name","pe","roe","roce","eps","ev_ebitda"}]
    sentiment_tone: str | None = None
    margin_pressure_flagged: bool = False  # from red-flag/sentiment scan -> nudge EBITDA margin default down


def hv(financials: dict, statement: str, key: str, which: str) -> float | None:
    pair = financials.get(statement, {}).get(key)
    if pair is None:
        return None
    return pair[0] if which == "cur" else pair[1]


def _write_hist_input(ws, row, col_letter, value, note_col=None):
    if value is None:
        cell = ws[f"{col_letter}{row}"]
        cell.value = 0
        cell.font = S.input_font()
        cell.fill = S.PLACEHOLDER_FILL
        cell.number_format = S.ACCOUNTING_FMT
    else:
        cell = ws[f"{col_letter}{row}"]
        cell.value = value
        cell.font = S.input_font()
        cell.number_format = S.ACCOUNTING_FMT
    return cell


def _year_headers(ws, row, latest_fy, label_suffix_hist="A", label_suffix_proj="E", start_col="C"):
    years = [latest_fy - 1, latest_fy] + [latest_fy + i for i in range(1, N_PROJ + 1)]
    suffixes = ["A", "A"] + ["E"] * N_PROJ
    start_idx = openpyxl.utils.column_index_from_string(start_col)
    for i, (yr, suf) in enumerate(zip(years, suffixes)):
        c = ws.cell(row=row, column=start_idx + i, value=f"FY{yr}{suf}")
        c.font = openpyxl.styles.Font(bold=True)
        c.alignment = openpyxl.styles.Alignment(horizontal="center")


# ---------------------------------------------------------------- Assumptions

def _build_assumptions(wb, m: ModelInputs):
    ws = wb.create_sheet("Assumptions")
    # Columns C-I are the 7 data columns (2 historical + 5 projected, same
    # as every other sheet) -- any per-row note MUST go in column J (10) or
    # later, never in C-I: column I is the live Y5 assumption cell, and
    # writing a text note into it (an earlier bug here) silently replaced a
    # number with a string, breaking every downstream formula that reads
    # that Y5 assumption (confirmed via a real GitHub Actions run producing
    # #VALUE!-propagating cells).
    for c, w in zip("ABCDEFGHIJ", [2, 38, 12, 12, 12, 12, 12, 12, 12, 55]):
        ws.column_dimensions[c].width = w

    S.style_title(ws, f"{m.company_name} -- Model Assumptions & Drivers", 1, 8)
    ws.cell(row=2, column=2, value="All inputs below are editable (blue). Values market with a note are generic placeholders -- override before relying on the output.").font = S.placeholder_note_font()

    S.style_section(ws, "GROWTH & MARGIN ASSUMPTIONS", 4, 2, 6, fill=S.SECTION_FILL)
    ws.cell(row=5, column=2, value="Driver")
    for i, pc in enumerate(PROJ_COLS):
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
        for yi, pc in enumerate(PROJ_COLS):
            cell = ws[f"{pc}{row}"]
            if row == 6 and growth_should_fade:
                terminal_proxy = 0.04
                faded = val + (terminal_proxy * 1.5 - val) * (yi / (N_PROJ - 1))
                cell.value = round(faded, 4)
            else:
                cell.value = round(val, 4)
            cell.font = S.input_font()
            cell.number_format = fmt
        row_note = note
        if row == 6 and growth_should_fade:
            row_note = f"{note} | {fade_explainer}" if note else fade_explainer
        if row_note:
            ws.cell(row=row, column=10, value=row_note).font = S.placeholder_note_font()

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

    S.style_section(ws, "NOTES", 30, 2, 6, fill=S.HISTORICAL_FILL)
    notes = [
        "Blue = hardcoded input (edit freely). Amber fill = no reliable historical base was extracted for this default -- it is a generic placeholder, verify before use.",
        "EBITDA margin default is back-solved from extracted PBT + Finance costs + Depreciation (a real accounting identity), not a separate extraction.",
        "Capex and Cash Flow Statement line items are NOT reliably extractable from the source PDF (documented limitation) -- Capex %, D&A roll-forward and the debt schedule below are therefore simplifying assumptions, not extracted facts.",
        "Debt is held flat across all projected years (no new issuance/repayment schedule) -- a deliberate simplification, not a forecast that debt will not change.",
    ]
    for i, n in enumerate(notes):
        ws.cell(row=31 + i, column=2, value=n).font = S.placeholder_note_font()
        ws.merge_cells(start_row=31 + i, start_column=2, end_row=31 + i, end_column=8)
    return ws


# --------------------------------------------------------------- Income Statement

def _build_income_statement(wb, m: ModelInputs):
    ws = wb.create_sheet("Income Statement")
    for c, w in zip("AB" + "".join(ALL_COLS), [2, 32] + [14] * len(ALL_COLS)):
        ws.column_dimensions[c].width = w
    r = IS_ROWS
    S.style_title(ws, f"{m.company_name} -- Income Statement (Rs crore)", 1, 9)
    S.style_section(ws, "INCOME STATEMENT", 4, 2, 8)
    _year_headers(ws, 5, m.latest_fy)

    labels = {r["revenue"]: "Revenue from operations", r["growth_memo"]: "  Revenue growth %",
              r["margin_memo"]: "  EBITDA margin %", r["ebitda"]: "EBITDA", r["da"]: "Less: Depreciation & amortisation",
              r["ebit"]: "EBIT", r["interest"]: "Less: Interest expense", r["pbt"]: "Profit before tax (PBT)",
              r["tax"]: "Less: Tax expense", r["pat"]: "Profit after tax (PAT)",
              r["dividends"]: "Less: Dividends paid", r["re_addition"]: "Retained earnings (addition)"}
    for row, text in labels.items():
        S.write_label(ws, row, 2, text, bold=(row in (r["ebitda"], r["pbt"], r["pat"])))

    pnl = m.financials.get("Profit and Loss", {})
    rev_pair = pnl.get("revenue")
    da_pair = pnl.get("depreciation")
    interest_pair = pnl.get("finance_costs")
    pbt_pair = pnl.get("pbt")
    tax_pair = pnl.get("tax_expense")
    pat_pair = pnl.get("pat")

    for i, col in enumerate(HIST_COLS):
        which = "cur" if i == 1 else "prior"
        _write_hist_input(ws, r["revenue"], col, rev_pair[0] if (rev_pair and which == "cur") else (rev_pair[1] if rev_pair else None))
        _write_hist_input(ws, r["da"], col, da_pair[0] if (da_pair and which == "cur") else (da_pair[1] if da_pair else None))
        _write_hist_input(ws, r["interest"], col, interest_pair[0] if (interest_pair and which == "cur") else (interest_pair[1] if interest_pair else None))
        _write_hist_input(ws, r["pbt"], col, pbt_pair[0] if (pbt_pair and which == "cur") else (pbt_pair[1] if pbt_pair else None))
        _write_hist_input(ws, r["tax"], col, tax_pair[0] if (tax_pair and which == "cur") else (tax_pair[1] if tax_pair else None))
        _write_hist_input(ws, r["pat"], col, pat_pair[0] if (pat_pair and which == "cur") else (pat_pair[1] if pat_pair else None))
        S.write_formula(ws, r["ebitda"], ws[f"{col}1"].column, f"={col}{r['pbt']}+{col}{r['interest']}+{col}{r['da']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["ebit"], ws[f"{col}1"].column, f"={col}{r['ebitda']}-{col}{r['da']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["margin_memo"], ws[f"{col}1"].column, f"={col}{r['ebitda']}/{col}{r['revenue']}", S.PERCENT_FMT)
        if col == "D":
            S.write_formula(ws, r["growth_memo"], 4, f"=D{r['revenue']}/C{r['revenue']}-1", S.PERCENT_FMT)
    ws.cell(row=r["dividends"], column=3, value="n/a").font = S.placeholder_note_font()
    ws.cell(row=r["dividends"], column=4, value="n/a -- historical dividend payout not reliably extracted").font = S.placeholder_note_font()

    for i, col in enumerate(PROJ_COLS):
        prev = HIST_COLS[-1] if i == 0 else PROJ_COLS[i - 1]
        S.write_formula(ws, r["revenue"], ws[f"{col}1"].column, f"={prev}{r['revenue']}*(1+Assumptions!{col}6)", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["growth_memo"], ws[f"{col}1"].column, f"={col}{r['revenue']}/{prev}{r['revenue']}-1", S.PERCENT_FMT)
        S.write_formula(ws, r["ebitda"], ws[f"{col}1"].column, f"={col}{r['revenue']}*Assumptions!{col}7", S.ACCOUNTING_FMT, bold=True, cross_sheet=True)
        S.write_formula(ws, r["margin_memo"], ws[f"{col}1"].column, f"={col}{r['ebitda']}/{col}{r['revenue']}", S.PERCENT_FMT)
        S.write_formula(ws, r["da"], ws[f"{col}1"].column, f"={col}{r['revenue']}*Assumptions!{col}9", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["ebit"], ws[f"{col}1"].column, f"={col}{r['ebitda']}-{col}{r['da']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["interest"], ws[f"{col}1"].column, f"='Balance Sheet'!$D${BS_ROWS['borrowings']}*Assumptions!{col}15", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["pbt"], ws[f"{col}1"].column, f"={col}{r['ebit']}-{col}{r['interest']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["tax"], ws[f"{col}1"].column, f"={col}{r['pbt']}*Assumptions!{col}8", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["pat"], ws[f"{col}1"].column, f"={col}{r['pbt']}-{col}{r['tax']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["dividends"], ws[f"{col}1"].column, f"={col}{r['pat']}*Assumptions!{col}11", S.ACCOUNTING_FMT, cross_sheet=True)
        S.write_formula(ws, r["re_addition"], ws[f"{col}1"].column, f"={col}{r['pat']}-{col}{r['dividends']}", S.ACCOUNTING_FMT)
    return ws


# --------------------------------------------------------------- Balance Sheet

def _build_balance_sheet(wb, m: ModelInputs):
    ws = wb.create_sheet("Balance Sheet")
    for c, w in zip("AB" + "".join(ALL_COLS), [2, 32] + [14] * len(ALL_COLS)):
        ws.column_dimensions[c].width = w
    r = BS_ROWS
    S.style_title(ws, f"{m.company_name} -- Balance Sheet (Rs crore, simplified)", 1, 9)
    ws.cell(row=2, column=2, value="Simplified operating balance sheet: carries only the lines that drive the cash-flow cycle. 'Other assets' absorbs Investments/Intangibles/other non-current & current assets not individually modeled -- it will NOT tie to the company's full reported Total Assets.").font = S.placeholder_note_font()
    S.style_section(ws, "ASSETS", 4, 2, 8)
    _year_headers(ws, 5, m.latest_fy)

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

    bs = m.financials.get("Balance Sheet", {})
    pairs = {k: bs.get(k) for k in ("ppe", "cash", "trade_receivables", "inventories",
                                     "equity_share_capital", "other_equity", "borrowings", "trade_payables_outstanding")}

    for i, col in enumerate(HIST_COLS):
        idx = 0 if col == "C" else 1  # pair[0]=current(latest), pair[1]=prior
        pick = (lambda pair: pair[1 - idx] if pair else None)
        _write_hist_input(ws, r["ppe"], col, pick(pairs["ppe"]))
        _write_hist_input(ws, r["cash"], col, pick(pairs["cash"]))
        _write_hist_input(ws, r["trade_receivables"], col, pick(pairs["trade_receivables"]))
        _write_hist_input(ws, r["inventories"], col, pick(pairs["inventories"]))
        _write_hist_input(ws, r["equity_share_capital"], col, pick(pairs["equity_share_capital"]))
        _write_hist_input(ws, r["other_equity"], col, pick(pairs["other_equity"]))
        _write_hist_input(ws, r["borrowings"], col, pick(pairs["borrowings"]))
        _write_hist_input(ws, r["trade_payables"], col, pick(pairs["trade_payables_outstanding"]))
        S.write_formula(ws, r["other_assets_plug"], ws[f"{col}1"].column,
                         f"={col}{r['total_equity_and_liabilities']}-({col}{r['ppe']}+{col}{r['cash']}+{col}{r['trade_receivables']}+{col}{r['inventories']})",
                         S.ACCOUNTING_FMT)

    for i, col in enumerate(PROJ_COLS):
        prev = HIST_COLS[-1] if i == 0 else PROJ_COLS[i - 1]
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

    for col in ALL_COLS:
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
    for c, w in zip("AB" + "".join(ALL_COLS) + "J", [2, 32] + [14] * len(ALL_COLS) + [55]):
        ws.column_dimensions[c].width = w
    r = CF_ROWS
    S.style_title(ws, f"{m.company_name} -- Cash Flow Statement (Rs crore)", 1, 9)
    S.style_section(ws, "CASH FLOW FROM OPERATIONS", 4, 2, 8)
    _year_headers(ws, 5, m.latest_fy)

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

    # Column C (oldest historical): no prior-year balance sheet to diff against.
    ws.cell(row=r["pat"], column=3, value="n/a -- no prior-year balance sheet available to compute opening deltas").font = S.placeholder_note_font()

    col = "D"
    cidx = ws[f"{col}1"].column
    S.write_formula(ws, r["pat"], cidx, f"='Income Statement'!{col}{IS_ROWS['pat']}", S.ACCOUNTING_FMT, cross_sheet=True)
    S.write_formula(ws, r["da"], cidx, f"='Income Statement'!{col}{IS_ROWS['da']}", S.ACCOUNTING_FMT, cross_sheet=True)
    S.write_formula(ws, r["delta_recv"], cidx, f"=-('Balance Sheet'!{col}{BS_ROWS['trade_receivables']}-'Balance Sheet'!C{BS_ROWS['trade_receivables']})", S.ACCOUNTING_FMT, cross_sheet=True)
    S.write_formula(ws, r["delta_payables"], cidx, f"=('Balance Sheet'!{col}{BS_ROWS['trade_payables']}-'Balance Sheet'!C{BS_ROWS['trade_payables']})", S.ACCOUNTING_FMT, cross_sheet=True)
    S.write_formula(ws, r["delta_inventory"], cidx, f"=-('Balance Sheet'!{col}{BS_ROWS['inventories']}-'Balance Sheet'!C{BS_ROWS['inventories']})", S.ACCOUNTING_FMT, cross_sheet=True)
    S.write_formula(ws, r["cfo"], cidx, f"={col}{r['pat']}+{col}{r['da']}+{col}{r['delta_recv']}+{col}{r['delta_payables']}+{col}{r['delta_inventory']}", S.ACCOUNTING_FMT, bold=True)
    S.write_input(ws, r["capex"], cidx, 0, S.ACCOUNTING_FMT)
    ws.cell(row=r["capex"], column=10, value="placeholder -- Capex not reliably extractable from the Cash Flow Statement (known table-extraction limitation)").font = S.placeholder_note_font()
    S.write_formula(ws, r["cfi"], cidx, f"=-{col}{r['capex']}", S.ACCOUNTING_FMT, bold=True)
    S.write_input(ws, r["dividends_paid"], cidx, 0, S.ACCOUNTING_FMT)
    ws.cell(row=r["dividends_paid"], column=10, value="placeholder -- actual historical dividend outflow not extracted").font = S.placeholder_note_font()
    S.write_input(ws, r["debt_raised"], cidx, 0, S.ACCOUNTING_FMT)
    S.write_formula(ws, r["cff"], cidx, f"=-{col}{r['dividends_paid']}+{col}{r['debt_raised']}", S.ACCOUNTING_FMT, bold=True)
    S.write_formula(ws, r["net_change_cash"], cidx, f"={col}{r['cfo']}+{col}{r['cfi']}+{col}{r['cff']}", S.ACCOUNTING_FMT, bold=True)
    S.write_formula(ws, r["opening_cash"], cidx, f"='Balance Sheet'!C{BS_ROWS['cash']}", S.ACCOUNTING_FMT, cross_sheet=True)
    S.write_formula(ws, r["closing_cash"], cidx, f"={col}{r['opening_cash']}+{col}{r['net_change_cash']}", S.ACCOUNTING_FMT, bold=True)

    for i, col in enumerate(PROJ_COLS):
        prev = HIST_COLS[-1] if i == 0 else PROJ_COLS[i - 1]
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
            ws.cell(row=r["debt_raised"], column=10,
                    value="assumed flat for the historical baseline year and held flat across all projected years "
                    "(simplification -- no issuance/repayment schedule)").font = S.placeholder_note_font()
        S.write_formula(ws, r["cff"], cidx, f"=-{col}{r['dividends_paid']}+{col}{r['debt_raised']}", S.ACCOUNTING_FMT, bold=True)
        S.write_formula(ws, r["net_change_cash"], cidx, f"={col}{r['cfo']}+{col}{r['cfi']}+{col}{r['cff']}", S.ACCOUNTING_FMT, bold=True)
        if i == 0:
            S.write_formula(ws, r["opening_cash"], cidx, f"='Balance Sheet'!D{BS_ROWS['cash']}", S.ACCOUNTING_FMT, cross_sheet=True)
        else:
            S.write_formula(ws, r["opening_cash"], cidx, f"={prev}{r['closing_cash']}", S.ACCOUNTING_FMT)
        S.write_formula(ws, r["closing_cash"], cidx, f"={col}{r['opening_cash']}+{col}{r['net_change_cash']}", S.ACCOUNTING_FMT, bold=True)
    return ws


# --------------------------------------------------------------- DCF

def _build_dcf(wb, m: ModelInputs):
    ws = wb.create_sheet("DCF")
    for c, w in zip("AB" + "".join(ALL_COLS), [2, 36] + [14] * len(ALL_COLS)):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- DCF Valuation (Rs crore)", 1, 9)
    S.style_section(ws, "UNLEVERED FREE CASH FLOW", 4, 2, 8)
    _year_headers(ws, 5, m.latest_fy)
    for col in HIST_COLS:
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

    for i, col in enumerate(PROJ_COLS):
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

    last_col = PROJ_COLS[-1]
    row += 1
    sum_pv_row = row
    S.write_label(ws, row, 2, "Sum of PV of explicit FCFs (Y1-Y5)", bold=True)
    S.write_formula(ws, row, 3, f"=SUM({PROJ_COLS[0]}{rr['pv_fcf']}:{last_col}{rr['pv_fcf']})", S.ACCOUNTING_FMT, bold=True)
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
    S.write_formula(ws, row, 4, f"='Balance Sheet'!D{BS_ROWS['borrowings']}-'Balance Sheet'!D{BS_ROWS['cash']}", S.ACCOUNTING_FMT, cross_sheet=True)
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
                "net_debt_row": net_debt_row, "shares_row": shares_row, "per_share_row": per_share_row}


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
    S.write_formula(ws, row, 3, f"='Income Statement'!D{IS_ROWS['pat']}/DCF!D{dcf_refs['shares_row']}", S.PRICE_FMT, cross_sheet=True)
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
            f"=(F{avg_row}*'Income Statement'!D{IS_ROWS['ebitda']}-DCF!D{dcf_refs['net_debt_row']})/DCF!D{dcf_refs['shares_row']}",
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
    fcf_range = f"DCF!${PROJ_COLS[0]}${fcf_row}:${PROJ_COLS[-1]}${fcf_row}"
    period_range = f"DCF!${PROJ_COLS[0]}${period_row}:${PROJ_COLS[-1]}${period_row}"
    last_fcf_cell = f"DCF!${PROJ_COLS[-1]}${fcf_row}"
    last_period_cell = f"DCF!${PROJ_COLS[-1]}${period_row}"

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
        lambda wacc_ref, mult_ref: f"'Income Statement'!{PROJ_COLS[-1]}{IS_ROWS['ebitda']}*{mult_ref}",
    )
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
    ws = wb.create_sheet("Dashboard")
    ws.sheet_properties.tabColor = "8E1C2F"  # Anup model's own dashboard tab color
    for c, w in zip("ABCDEFGHIJKLMNOP", [2] + [12] * 15):
        ws.column_dimensions[c].width = w
    S.style_title(ws, f"{m.company_name} -- Valuation Dashboard", 1, 12)

    is_ws, comps_ws, dcf_ws = wb["Income Statement"], wb["Comps"], wb["DCF"]
    last_col_idx = openpyxl.utils.column_index_from_string(ALL_COLS[-1])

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
    for i in range(len(ALL_COLS)):
        color = NAVY if i < len(HIST_COLS) else LIGHT_BLUE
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

    # ---- Chart 4: EV/EBITDA vs EBITDA margin (peer scatter, Anup-style) ----
    if m.peer_comps and comps_refs.get("has_ev_ebitda"):
        last_peer_row = 4 + len(m.peer_comps)
        scatter = ScatterChart()
        scatter.title = "Peer EV/EBITDA vs. ROE %"
        xvalues = Reference(comps_ws, min_col=4, max_col=4, min_row=5, max_row=last_peer_row)
        yvalues = Reference(comps_ws, min_col=6, max_col=6, min_row=5, max_row=last_peer_row)
        s = Series(yvalues, xvalues, title="Peers")
        s.marker.symbol = "circle"
        s.graphicalProperties.line.noFill = True
        scatter.series.append(s)
        scatter.x_axis.title = "ROE %"
        scatter.y_axis.title = "EV/EBITDA"
        scatter.height, scatter.width = 8, 14
        ws.add_chart(scatter, "B40")

    row = 56
    ws.cell(row=row, column=2, value="Style notes").font = openpyxl.styles.Font(bold=True)
    notes = [
        "Chart types (clustered bar, line, scatter) and the football-field technique (stacked horizontal bar: invisible 'low' series + solid-navy '#1F4E79' range series, overlap=100) are taken directly from github.com/Nnd1106/anup-engineering-model's own 'Graphical Representation' sheet.",
        "The navy #1F4E79 used throughout matches that model's own chart color.",
        "Two-tone actual-vs-forecast bar coloring and the sensitivity conditional-formatting heatmap (on the Sensitivity tab) are additions for this round's brief -- Anup's own model does not use either.",
    ]
    for i, n in enumerate(notes):
        ws.cell(row=row + 1 + i, column=2, value=n).font = S.placeholder_note_font()
        ws.merge_cells(start_row=row + 1 + i, start_column=2, end_row=row + 1 + i, end_column=12)
    return ws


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
) -> Path:
    """Builds the full linked model + DCF + comps + sensitivity + dashboard
    workbook and saves it to out_path. Every number in it is either a
    hardcoded (blue) input seeded from model_data.extract_financials() /
    fetch_ratios(), or a genuine openpyxl formula string -- no AI model of
    any kind runs as part of building this file."""
    m = ModelInputs(
        company_name=company_name, latest_fy=latest_fy, financials=financials,
        shares_outstanding_cr=shares_outstanding_cr, current_price=current_price,
        peer_comps=peer_comps or [], margin_pressure_flagged=margin_pressure_flagged,
    )
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    _build_assumptions(wb, m)
    _build_income_statement(wb, m)
    _build_balance_sheet(wb, m)
    _build_cash_flow(wb, m)
    _, dcf_refs = _build_dcf(wb, m)
    _, comps_refs = _build_comps(wb, m, dcf_refs)
    _build_sensitivity(wb, m, dcf_refs)
    _build_dashboard(wb, m, dcf_refs, comps_refs)

    wb.active = 0
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path
