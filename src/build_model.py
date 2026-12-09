"""Orchestrates the financial-model feature end to end: resolve the company
on screener.in, fetch its annual report, extract historical financials from
its own tables (Table Transformer, already used elsewhere in this project),
pull trading multiples for the subject and its sector peers (screener.in's
free ratios panel, no table extraction needed for this part), and hand all
of it to financial_model.build_financial_model() to produce the workbook.

Every step here is deterministic Python (HTTP fetch, regex extraction,
openpyxl) or the free local Table Transformer -- nothing in this module
calls Claude, OpenAI, or any other paid LLM API. The one place an LLM
*could* have been reached for ("what should the default assumptions be?")
is instead answered by plain accounting identities and extracted history,
per this feature's own requirement to avoid AI where simple arithmetic
already does the job.
"""
from __future__ import annotations

import datetime as _dt
import re
import sys
from pathlib import Path

from .fetch import FetchError, fetch_quarterly_results, fetch_ratios, find_peers, resolve_company
from .financial_model import build_financial_model
from .historical import fetch_historical_series
from .market_data import fetch_daily_closes, ticker_from_screener_slug
from .tables import TableExtractor

DATA_DIR = Path(__file__).resolve().parent.parent / "data"


def _slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


def _default_latest_fy() -> int:
    """Indian fiscal years run April-March. A quick, honest heuristic for
    'which FY just closed' -- not a substitute for passing --latest-fy
    explicitly when the exact filing year matters."""
    today = _dt.date.today()
    return today.year if today.month <= 3 else today.year + 1


def _margin_pressure_from_history(financials: dict) -> bool:
    """Deterministic stand-in for the optional 'let red-flags/sentiment
    inform defaults' nice-to-have: if the company's own extracted EBITDA
    margin (PBT + Interest + D&A, over Revenue) fell year-on-year, flag it
    so the Assumptions tab nudges its default margin down a touch -- no LLM
    needed, this is just the two years of data model_data.py already pulled
    out of the filing."""
    pnl = financials.get("Profit and Loss", {})
    pbt, interest, da, revenue = pnl.get("pbt"), pnl.get("finance_costs"), pnl.get("depreciation"), pnl.get("revenue")
    if not all((pbt, interest, da, revenue)):
        return False
    cur_margin = (pbt[0] + interest[0] + da[0]) / revenue[0]
    prior_margin = (pbt[1] + interest[1] + da[1]) / revenue[1]
    return cur_margin < prior_margin


def build_model_for_company(
    company: str | None = None,
    ticker: str | None = None,
    num_peers: int = 2,
    latest_fy: int | None = None,
    out_dir: Path | str = "output",
    max_annual_reports: int = 3,
) -> Path:
    query = ticker or company
    if not query:
        raise ValueError("Provide company or ticker")

    print(f"[build_model] resolving '{query}' on screener.in...", file=sys.stderr)
    match = resolve_company(query)
    primary_name, primary_slug = match["name"], match["url"]

    # Slugify the user's own query, not the resolved official name -- matches
    # cli_analyze.py's single/multiyear/peer modes exactly, so this mode
    # reuses the same cached data/<slug>/annual_report*.pdf files they
    # already fetched instead of re-downloading under a second, slightly
    # different directory name (resolve_company often appends "Ltd" etc.
    # to the name).
    data_dir = DATA_DIR / _slugify(query)

    print(f"[build_model] fetching up to {max_annual_reports} annual report(s) "
          f"and extracting tables (Table Transformer, local/free) from each...", file=sys.stderr)
    extractor = TableExtractor()
    try:
        financials_series, hist_years, financials, report_sources = fetch_historical_series(
            data_dir, primary_slug, extractor, max_reports=max_annual_reports,
        )
    finally:
        extractor.unload()
    if not hist_years:
        raise FetchError(f"Could not fetch or extract any annual report for '{query}'.")

    print("[build_model] fetching quarterly results (screener.in, for half-yearly figures, if published)...", file=sys.stderr)
    try:
        quarterly = fetch_quarterly_results(primary_slug)
    except FetchError as exc:
        print(f"[build_model] NOTE: no quarterly/half-yearly data available ({exc})", file=sys.stderr)
        quarterly = None

    print("[build_model] fetching subject + peer trading multiples (screener.in ratios panel)...", file=sys.stderr)
    try:
        subject_ratios = fetch_ratios(primary_slug)
    except FetchError as exc:
        print(f"[build_model] WARNING: could not fetch subject ratios ({exc}); "
              f"shares outstanding / current price will be placeholders", file=sys.stderr)
        subject_ratios = {}

    shares_cr = None
    current_price = subject_ratios.get("Current Price")
    if subject_ratios.get("Market Cap") and current_price:
        shares_cr = subject_ratios["Market Cap"] / current_price

    # Yahoo Finance's own previous-trading-day close -- preferred over
    # screener.in's "Current Price" for valuation purposes (it can lag;
    # Yahoo's daily chart is refreshed every close) -- and the one place
    # this project gets a real historical daily-return series from, for
    # the Risk Analysis tab's VaR / Expected Shortfall. Best-effort: a
    # ticker mismatch (e.g. after a corporate action renames/delists the
    # old NSE symbol) or a network hiccup just means no price series and
    # a fallback to screener.in's own current price, never a crash.
    price_series = None
    ticker = ticker_from_screener_slug(primary_slug)
    if ticker:
        print(f"[build_model] fetching daily closes for {ticker}.NS (Yahoo Finance, free)...", file=sys.stderr)
        try:
            price_series = fetch_daily_closes(ticker, range_="2y")
            current_price = price_series.latest_close
        except FetchError as exc:
            print(f"[build_model] WARNING: could not fetch Yahoo Finance price history for {ticker}.NS ({exc}); "
                  f"falling back to screener.in's current price, and the Risk Analysis tab will be skipped", file=sys.stderr)

    peer_comps = []
    try:
        peers = find_peers(primary_slug, limit=num_peers)
    except FetchError as exc:
        print(f"[build_model] WARNING: could not discover peers ({exc})", file=sys.stderr)
        peers = []
    for peer in peers:
        try:
            pr = fetch_ratios(peer["screener_url"])
            peer_comps.append({
                "name": peer["name"], "pe": pr.get("Stock P/E"),
                "roe": pr.get("ROE"), "roce": pr.get("ROCE"), "ev_ebitda": None,
            })
        except FetchError as exc:
            print(f"[build_model] WARNING: skipping peer {peer.get('name')} ({exc})", file=sys.stderr)

    margin_pressure = _margin_pressure_from_history(financials)

    out_path = Path(out_dir) / "financial_model.xlsx"
    print(f"[build_model] building workbook -> {out_path}...", file=sys.stderr)
    build_financial_model(
        company_name=primary_name,
        latest_fy=latest_fy or max(hist_years) or _default_latest_fy(),
        financials=financials,
        out_path=out_path,
        shares_outstanding_cr=shares_cr,
        current_price=current_price,
        peer_comps=peer_comps,
        margin_pressure_flagged=margin_pressure,
        hist_years=hist_years,
        financials_series=financials_series,
        quarterly=quarterly,
        report_sources=report_sources,
        screener_url=primary_slug,
        price_series=price_series,
    )
    print(f"[build_model] done: {out_path}", file=sys.stderr)
    return out_path
