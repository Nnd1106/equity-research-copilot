"""Builds a multi-year (up to 6 distinct fiscal years) historical time
series per financial-statement line item, for the financial-model feature
(`build_model.py`) -- not to be confused with `multiyear.py`'s YoY
red-flag/sentiment analysis, which is a different feature entirely.

Every Indian annual report already shows its current and prior year side
by side in each statement, so fetching report N and report N-2 (not N and
N-1) covers 4 distinct years from only 2 downloads, with no overlap to
reconcile. Fetching 3 reports this way (indices 0, 2, 4 of screener.in's
own "Annual reports" list, newest first) covers 6 distinct years from only
3 PDF downloads/extractions -- the same free, local Table Transformer
extraction `model_data.py` already does for the single-report case, just
run 3 times instead of once.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

from .fetch import FetchError, download_pdf, find_annual_reports, winlong
from .model_data import extract_financials
from .parse import extract_pages
from .tables import TableExtractor

MAX_REPORTS = 3  # -> up to 6 distinct fiscal years


def _year_from_label(label: str) -> int | None:
    m = re.search(r"(\d{4})", label)
    return int(m.group(1)) if m else None


def fetch_historical_series(
    data_dir: Path,
    screener_slug_url: str,
    extractor: TableExtractor,
    max_reports: int = MAX_REPORTS,
) -> tuple[dict, list[int], dict, list[dict]]:
    """Returns (series, years, latest_financials, sources):
      - series[statement][key] = {year: value}, across every distinct
        fiscal year any fetched report covered.
      - years: sorted ascending list of those distinct fiscal years.
      - latest_financials: the single most recent report's own
        extract_financials() result, in its original (current, prior)
        pair-per-key form -- kept as-is (not reassembled from `series`) so
        callers that need that exact shape (e.g. the revenue/total-income
        proxy flag, or the margin-pressure YoY check) keep working
        unchanged.
      - sources: [{"label": "Annual Report 2026", "url": "https://..."}],
        one per report actually fetched and extracted (not every one
        merely found/skipped) -- for the Home tab's citations, so every
        number on the sheet traces back to a real, clickable filing.

    Best-effort throughout: a company with fewer annual reports on
    screener.in than `max_reports` simply yields fewer years. Only raises
    if not even one report/PDF could be found at all."""
    try:
        reports = find_annual_reports(screener_slug_url, limit=max_reports * 2)
    except FetchError:
        reports = []
    if not reports:
        raise FetchError("No annual reports found on screener.in for this company.")

    # Every OTHER report (see module docstring): maximizes distinct years
    # covered per PDF actually fetched and extracted.
    picked = reports[0::2][:max_reports]

    series: dict = {"Profit and Loss": {}, "Balance Sheet": {}}
    years: set[int] = set()
    latest_financials: dict = {}
    sources: list[dict] = []

    for i, report in enumerate(picked):
        latest_yr = _year_from_label(report.label)
        # Flat, not a per-year subdirectory: Windows' ~260-char MAX_PATH is a
        # real constraint here (this project's data/ lives several folders
        # deep inside a Claude Code scratch workspace by default), and every
        # extra path segment eats into that budget for no benefit. The
        # newest report (i == 0) reuses the single-report flow's own
        # "annual_report.pdf" name so this doesn't re-download/duplicate
        # what a prior single-report run already cached.
        if i == 0:
            dest = data_dir / "annual_report.pdf"
        else:
            tag = str(latest_yr) if latest_yr else report.label.replace(" ", "_")
            dest = data_dir / f"annual_report_{tag}.pdf"
        # winlong(): a plain dest.exists()/open() can silently fail on
        # Windows once the full absolute path (data dir + company slug +
        # filename) crosses the ~260-char MAX_PATH limit -- the same
        # failure mode download_pdf() itself guards against. A longer
        # company slug (e.g. "reliance-industries" vs "infosys") is
        # enough to push an otherwise-fine path over that line, so every
        # open of this file needs the same guard, not just the write.
        if not winlong(dest).exists():
            print(f"[historical] fetching {report.label}...", file=sys.stderr)
            try:
                download_pdf(report.pdf_url, dest)
            except FetchError as exc:
                print(f"[historical] WARNING: could not fetch {report.label} ({exc}); skipping", file=sys.stderr)
                continue
        print(f"[historical] extracting tables from {report.label}...", file=sys.stderr)
        pages = extract_pages(winlong(dest))
        tables = extractor.extract_all(winlong(dest), pages)
        financials = extract_financials(tables)
        if i == 0:
            latest_financials = financials
        sources.append({"label": report.label, "url": report.pdf_url})

        prior_yr = latest_yr - 1 if latest_yr else None
        for stmt in ("Profit and Loss", "Balance Sheet"):
            for key, pair in financials.get(stmt, {}).items():
                if not (isinstance(pair, tuple) and len(pair) == 2):
                    continue
                cur, prior = pair
                bucket = series[stmt].setdefault(key, {})
                # A later (older) report re-covering a year an earlier
                # (newer) report already supplied is never expected, given
                # the stride-2 pick above, but if screener.in's own archive
                # has a gap and two picks DO overlap, prefer the newer
                # report's figure -- it's the one less likely to have been
                # itself later restated.
                if latest_yr is not None and latest_yr not in bucket:
                    bucket[latest_yr] = cur
                if prior_yr is not None and prior_yr not in bucket:
                    bucket[prior_yr] = prior
        if latest_yr:
            years.add(latest_yr)
        if prior_yr:
            years.add(prior_yr)

    return series, sorted(years), latest_financials, sources
