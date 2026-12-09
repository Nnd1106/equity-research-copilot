"""Daily closing prices for an NSE-listed stock, for two things this project
needs that screener.in's ratios panel doesn't give us: a genuinely current
("previous trading day's close") market price, and a real historical return
series to compute Value-at-Risk / Expected Shortfall from (financial_model's
Risk Analysis tab) -- instead of guessing a volatility assumption the way
the Monte Carlo tab's WACC/growth draws already admit to doing.

Source: Yahoo Finance's public chart JSON endpoint (query1.finance.yahoo.com),
unauthenticated, no API key -- the same one the trader-alerts skill uses for
NSE price checks. Deterministic HTTP + JSON parsing only, no AI/LLM, in
keeping with this whole project's build/run-time rule.
"""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass

import requests

from .fetch import HEADERS, FetchError, REQUEST_TIMEOUT

YAHOO_CHART_URL = "https://query1.finance.yahoo.com/v8/finance/chart/{symbol}"


@dataclass
class PriceSeries:
    symbol: str          # e.g. "TATAMOTORS.NS"
    dates: list          # datetime.date, ascending
    closes: list         # float, same length as dates
    as_of: _dt.date       # date of the latest close
    latest_close: float


def ticker_from_screener_slug(screener_slug_url: str) -> str | None:
    """screener.in's own slug URL embeds the exact NSE/BSE trading symbol
    used to build its page ("/company/TATAMOTORS/consolidated/" ->
    "TATAMOTORS") -- reusing it means this module needs no separate ticker
    lookup/guessing step, and stays consistent with whatever company
    resolve_company() already matched."""
    import re
    m = re.search(r"/company/([A-Za-z0-9&-]+)/", screener_slug_url)
    return m.group(1).upper() if m else None


def fetch_daily_closes(ticker: str, range_: str = "2y") -> PriceSeries:
    """ticker: bare NSE symbol (e.g. "TATAMOTORS"), ".NS" appended here.

    Raises FetchError on any network/parse failure or an empty series --
    callers should treat that as "no live price data", same pattern as
    every other fetch in this project (missing beats fabricated)."""
    symbol = f"{ticker}.NS"
    url = YAHOO_CHART_URL.format(symbol=symbol)
    try:
        resp = requests.get(
            url, headers=HEADERS, timeout=REQUEST_TIMEOUT,
            params={"range": range_, "interval": "1d", "events": "div,splits"},
        )
    except requests.RequestException as exc:
        raise FetchError(f"Network error fetching Yahoo Finance chart for {symbol}: {exc}") from exc
    if resp.status_code != 200:
        raise FetchError(f"Yahoo Finance chart request for {symbol} failed: HTTP {resp.status_code}")
    try:
        payload = resp.json()
    except ValueError as exc:
        raise FetchError(f"Yahoo Finance chart for {symbol} returned unparseable JSON: {exc}") from exc

    chart = payload.get("chart", {})
    if chart.get("error"):
        raise FetchError(f"Yahoo Finance chart for {symbol}: {chart['error']}")
    results = chart.get("result") or []
    if not results:
        raise FetchError(f"Yahoo Finance chart for {symbol} returned no result (likely an unlisted/incorrect symbol).")
    result = results[0]
    timestamps = result.get("timestamp") or []
    quote = (result.get("indicators", {}).get("quote") or [{}])[0]
    closes = quote.get("close") or []
    if not timestamps or not closes:
        raise FetchError(f"Yahoo Finance chart for {symbol} returned no price series.")

    dates, clean_closes = [], []
    for ts, close in zip(timestamps, closes):
        if close is None:
            continue
        dates.append(_dt.datetime.fromtimestamp(ts, tz=_dt.timezone.utc).date())
        clean_closes.append(float(close))
    if not clean_closes:
        raise FetchError(f"Yahoo Finance chart for {symbol}: every close in range was null (delisted or no trading history).")

    return PriceSeries(
        symbol=symbol, dates=dates, closes=clean_closes,
        as_of=dates[-1], latest_close=clean_closes[-1],
    )
