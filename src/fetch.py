"""Locate and download an Indian-listed company's latest annual report PDF.

Strategy (no API keys, no paid services):
  1. Resolve the company name/ticker to a listing slug using screener.in's
     public, keyless search endpoint (screener.in aggregates NSE/BSE filings
     for virtually every main-board listed company).
  2. Fetch the company's screener.in page and parse the "Annual reports"
     document list, which links directly to the filing hosted on bseindia.com
     or nseindia.com (these are plain static-file downloads, not the bot-
     protected AJAX APIs those exchanges put in front of their own search
     UIs -- NSE in particular returns HTTP 403 from any non-browser client
     for its own site, so it cannot be scraped directly; see README).
  3. Download the first (= most recent) PDF in that list.

If any step fails, raise FetchError with a message explaining exactly what
was tried and what went wrong -- callers should catch this and tell the user
to supply --pdf-url or --local-file instead of crashing silently.
"""
from __future__ import annotations

import re
import shutil
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urljoin

import requests

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/120.0 Safari/537.36"
)
HEADERS = {"User-Agent": USER_AGENT, "Accept-Language": "en-US,en;q=0.9"}
SCREENER_SEARCH_URL = "https://www.screener.in/api/company/search/"
SCREENER_BASE = "https://www.screener.in"
REQUEST_TIMEOUT = 30


class FetchError(RuntimeError):
    """Raised when the annual report cannot be located or downloaded."""


@dataclass
class ReportMatch:
    company_name: str
    screener_slug: str  # e.g. "/company/TVSMOTOR/consolidated/"
    pdf_url: str
    label: str  # e.g. "Annual Report 2026"


def _get(url: str, **kwargs) -> requests.Response:
    try:
        resp = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT, **kwargs)
    except requests.RequestException as exc:
        raise FetchError(f"Network error fetching {url}: {exc}") from exc
    return resp


def resolve_company(query: str) -> dict:
    """Resolve a free-text company name or ticker to a screener.in listing.

    Returns a dict like {"id": 3502, "name": "TVS Motor Company Ltd",
    "url": "/company/TVSMOTOR/consolidated/"}.
    """
    resp = _get(SCREENER_SEARCH_URL, params={"q": query})
    if resp.status_code != 200:
        raise FetchError(
            f"screener.in search failed for '{query}': HTTP {resp.status_code}. "
            "The company may not be listed, or screener.in may be temporarily "
            "unreachable. Use --pdf-url or --local-file to supply the report "
            "directly."
        )
    try:
        results = resp.json()
    except ValueError as exc:
        raise FetchError(f"screener.in search returned unparseable JSON: {exc}") from exc
    if not results:
        raise FetchError(
            f"No company matching '{query}' was found on screener.in. This "
            "usually means it is not a main-board NSE/BSE listed company, or "
            "the name/ticker is misspelled. Use --pdf-url or --local-file to "
            "supply the report directly."
        )
    return results[0]


def _screener_page_html(screener_slug_url: str) -> tuple[str, str]:
    """Fetch the screener.in company page (consolidated preferred, standalone
    fallback), returning (html, url_used)."""
    candidate_paths = [screener_slug_url]
    if not screener_slug_url.rstrip("/").endswith("consolidated"):
        candidate_paths.append(screener_slug_url.rstrip("/") + "/consolidated/")
    else:
        candidate_paths.append(screener_slug_url.replace("/consolidated/", "/"))

    last_error = None
    for path in candidate_paths:
        url = urljoin(SCREENER_BASE, path)
        resp = _get(url)
        if resp.status_code != 200:
            last_error = f"HTTP {resp.status_code} for {url}"
            continue
        return resp.text, url
    raise FetchError(f"Could not load screener.in page for {screener_slug_url}: {last_error}")


def find_annual_reports(screener_slug_url: str, limit: int = 1) -> list[ReportMatch]:
    """Parse a screener.in company page and return up to `limit` annual report
    links, newest first."""
    html, url = _screener_page_html(screener_slug_url)
    matches = _parse_annual_reports_section(html, limit=limit)
    if not matches:
        raise FetchError(
            f"Could not find an annual report link on screener.in page {url}. "
            "The company page may not publish a standard documents section. "
            "Use --pdf-url or --local-file to supply the report directly."
        )
    return matches


def find_latest_annual_report(screener_slug_url: str) -> ReportMatch:
    return find_annual_reports(screener_slug_url, limit=1)[0]


def _parse_annual_reports_section(html: str, limit: int = 1) -> list[ReportMatch]:
    # Isolate the "documents annual-reports" block to avoid matching
    # unrelated PDF links elsewhere on the page (credit ratings, concalls...).
    section_start = html.find('class="documents annual-reports')
    if section_start == -1:
        return []
    window = html[section_start : section_start + 2000 * max(limit, 4)]
    matches = re.findall(r'<a\s+href="([^"]+)"[^>]*>\s*(Annual Report[^<]*)</a>', window)
    results = []
    for pdf_url, label in matches[:limit]:
        results.append(ReportMatch(company_name="", screener_slug="", pdf_url=pdf_url, label=label.strip()))
    return results


def find_peers(screener_slug_url: str, limit: int = 3) -> list[dict]:
    """Parse screener.in's 'Peer comparison' table and return up to `limit`
    peer companies (excluding the company itself) as
    [{"name": ..., "screener_url": "/company/SLUG/consolidated/"}, ...].
    screener.in groups companies by its own industry classification, which is
    a reasonable free proxy for "sector peers" -- it is not guaranteed to
    match a human analyst's peer set exactly."""
    # The peer table renders fully on screener's standalone (non-consolidated)
    # page; the consolidated view truncates it to one row in testing.
    standalone_url = re.sub(r"/consolidated/?$", "/", screener_slug_url.rstrip("/") + "/")
    url = urljoin(SCREENER_BASE, standalone_url)
    resp = _get(url)
    if resp.status_code != 200:
        raise FetchError(f"Could not load screener.in page {url} for peer discovery: HTTP {resp.status_code}")
    html = resp.text
    idx = html.lower().find("peer comparison")
    if idx == -1:
        raise FetchError(f"No 'Peer comparison' section found on {url}")
    window = html[idx : idx + 40000]
    rows = re.findall(r'<a href="(/company/[^"]+)"[^>]*>\s*([^<]+?)\s*</a>', window)
    # The company's own slug is the segment right after "/company/", not the
    # trailing "/consolidated/" every link in this table happens to share.
    own_match = re.match(r"/company/([^/]+)/", screener_slug_url)
    own_slug = own_match.group(1).upper() if own_match else ""
    peers = []
    seen = set()
    for href, name in rows:
        slug_match = re.match(r"/company/([^/]+)/", href)
        if not slug_match:
            continue
        slug = slug_match.group(1)
        if slug.upper() == own_slug or slug in seen or slug.isdigit():
            continue
        if "#" in name or name.strip().lower().startswith("view "):
            continue  # e.g. "View Consolidated" self-link
        seen.add(slug)
        peers.append({"name": name.strip(), "screener_url": href})
        if len(peers) >= limit:
            break
    if not peers:
        raise FetchError(f"'Peer comparison' section on {url} had no usable peer rows")
    return peers


def winlong(p: Path) -> Path:
    """Windows' traditional ~260-char MAX_PATH silently fails plain
    open()/mkdir() calls on an absolute path past that length -- easy to
    hit here since this project's data/ can end up several folders deep
    (e.g. inside a Claude Code scratch workspace) before the company
    slug and filename are even added. The '\\\\?\\' extended-length prefix
    tells Win32 to skip that legacy limit entirely; it's a no-op on any
    other OS (the prefix is only recognized, and only needed, on Windows)."""
    if __import__("os").name != "nt":
        return p
    resolved = str(p.resolve())
    return Path(resolved) if resolved.startswith("\\\\?\\") else Path("\\\\?\\" + resolved)


def download_pdf(url: str, dest_path: Path) -> Path:
    resp = _get(url, stream=True)
    if resp.status_code != 200:
        raise FetchError(f"Download failed for {url}: HTTP {resp.status_code}")
    content_type = resp.headers.get("Content-Type", "")
    if "pdf" not in content_type.lower() and not url.lower().endswith(".pdf"):
        raise FetchError(
            f"URL did not return a PDF (Content-Type: {content_type or 'unknown'}): {url}"
        )
    winlong(dest_path.parent).mkdir(parents=True, exist_ok=True)
    long_dest = winlong(dest_path)
    tmp_path = long_dest.with_suffix(long_dest.suffix + ".part")
    with open(tmp_path, "wb") as f:
        for chunk in resp.iter_content(chunk_size=1 << 16):
            f.write(chunk)
    tmp_path.replace(long_dest)
    # Plain dest_path.stat() on an un-prefixed, over-~260-char path crashes
    # here exactly like the open() calls above did -- the whole point of
    # winlong(); this stat must go through it too, not just the write.
    size_mb = long_dest.stat().st_size / 1e6
    if size_mb < 0.05:
        raise FetchError(f"Downloaded file from {url} is suspiciously small ({size_mb:.3f} MB)")
    return dest_path


def fetch_annual_report(
    out_path: Path,
    company: str | None = None,
    ticker: str | None = None,
    pdf_url: str | None = None,
    local_file: str | None = None,
) -> Path:
    """Resolve, by priority: local_file > pdf_url > company/ticker auto-lookup."""
    if local_file:
        src = Path(local_file)
        if not src.exists():
            raise FetchError(f"--local-file does not exist: {local_file}")
        out_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy(src, out_path)
        return out_path

    if pdf_url:
        return download_pdf(pdf_url, out_path)

    query = ticker or company
    if not query:
        raise FetchError("Provide --company, --ticker, --pdf-url, or --local-file")

    match = resolve_company(query)
    report = find_latest_annual_report(match["url"])
    return download_pdf(report.pdf_url, out_path)


def fetch_from_screener_url(out_path: Path, screener_url: str) -> Path:
    """Fetch the latest annual report for a company we already have a
    screener.in URL for (used for peer-comparison mode, where find_peers()
    already resolved each peer -- no need to re-run name search)."""
    report = find_latest_annual_report(screener_url)
    return download_pdf(report.pdf_url, out_path)


def fetch_ratios(screener_slug_url: str) -> dict:
    """Parse screener.in's 'top ratios' panel (Market Cap, Current Price,
    Stock P/E, Book Value, Dividend Yield, ROCE, ROE, Face Value, etc.) for
    one company -- used for comps-based valuation (no table extraction or
    any model needed, this is a free, instant, keyless scrape).

    Returns {name: float} (or {name: [v1, v2]} for a two-number ratio like
    "High / Low"). This panel does NOT publish EV/EBITDA -- that key is
    simply absent from the result; callers must handle missing keys rather
    than assume every ratio is always present."""
    standalone_url = re.sub(r"/consolidated/?$", "/", screener_slug_url.rstrip("/") + "/")
    url = urljoin(SCREENER_BASE, standalone_url)
    resp = _get(url)
    if resp.status_code != 200:
        raise FetchError(f"Could not load screener.in page {url} for ratios: HTTP {resp.status_code}")
    html = resp.text
    idx = html.find('id="top-ratios"')
    if idx == -1:
        raise FetchError(f"No 'top ratios' panel found on {url}")
    window = html[idx : idx + 6000]
    items = re.findall(r'<li class="flex flex-space-between"[^>]*>(.*?)</li>', window, re.S)
    ratios: dict = {}
    for item in items:
        name_match = re.search(r'<span class="name">\s*(.*?)\s*</span>', item, re.S)
        if not name_match:
            continue
        name = re.sub(r"\s+", " ", name_match.group(1)).strip()
        numbers = re.findall(r'<span class="number">\s*([\d,.\-]+)\s*</span>', item)
        values = [float(n.replace(",", "")) for n in numbers]
        if not values:
            continue
        ratios[name] = values[0] if len(values) == 1 else values
    return ratios


def fetch_quarterly_results(screener_slug_url: str) -> dict:
    """Parse screener.in's 'Quarterly Results' table (Sales, Net Profit --
    free, keyless, same page as fetch_ratios()). Indian listed companies
    disclose quarterly, not half-yearly, figures to the exchanges; this is
    the source `_build_half_yearly_note` sums into H1/H2 totals.

    Returns {"dates": ["2023-09-30", ...], "sales": [float|None, ...],
    "net_profit": [float|None, ...]}, oldest quarter first, same length and
    order for every list. A company whose screener.in page has no quarterly
    section (rare, but seen for some newly-listed or thinly-covered names)
    raises FetchError -- callers should treat that as "not available", not
    retry."""
    standalone_url = re.sub(r"/consolidated/?$", "/", screener_slug_url.rstrip("/") + "/")
    url = urljoin(SCREENER_BASE, standalone_url)
    resp = _get(url)
    if resp.status_code != 200:
        raise FetchError(f"Could not load screener.in page {url} for quarterly results: HTTP {resp.status_code}")
    html = resp.text
    idx = html.find('id="quarters"')
    if idx == -1:
        raise FetchError(f"No 'Quarterly Results' section found on {url}")
    end = html.find("</table>", idx)
    table = html[idx:end] if end != -1 else html[idx : idx + 40000]

    dates = re.findall(r'data-date-key="(\d{4}-\d{2}-\d{2})"', table)
    if not dates:
        raise FetchError(f"Quarterly Results table on {url} had no dated columns")

    def _row(label: str) -> list[float | None]:
        # The label cell wraps its text in a toggle <button> (for rows with
        # a YoY-growth expander, e.g. "Sales<span>+</span>") rather than
        # holding it as plain text, and a separate *hidden* <tr> repeats the
        # same label for that growth sub-row -- so every <tr> is scanned,
        # tags stripped from its first <td>, and the hidden/growth one is
        # skipped by its own distinct label ("YoY ... growth").
        for row_attrs, body in re.findall(r"<tr([^>]*)>(.*?)</tr>", table, re.S):
            if "hidden" in row_attrs:
                continue
            first_td = re.search(r'<td class="text">(.*?)</td>', body, re.S)
            if not first_td:
                continue
            row_label = re.sub(r"<[^>]+>", "", first_td.group(1))
            row_label = re.sub(r"&nbsp;", " ", row_label)
            row_label = re.sub(r"\s+", " ", row_label).strip().rstrip("+").strip()
            if row_label != label:
                continue
            cells = re.findall(r'<td[^>]*>\s*([\d,.\-]*)\s*</td>', body)
            out: list[float | None] = []
            for c in cells[: len(dates)]:
                c = c.strip()
                out.append(float(c.replace(",", "")) if c else None)
            return out
        return []

    return {"dates": dates, "sales": _row("Sales"), "net_profit": _row("Net Profit")}


def fetch_annual_reports_multi(
    out_dir: Path,
    years: int = 2,
    company: str | None = None,
    ticker: str | None = None,
) -> list[tuple[str, Path]]:
    """Fetch the `years` most recent annual reports for one company.

    Returns [(label, pdf_path), ...] newest first, e.g.
    [("Annual Report 2026", .../2026/annual_report.pdf), ("Annual Report 2025", ...)].
    Raises FetchError if fewer than `years` reports could be found/downloaded
    (it still returns whatever it did manage, via the exception's .partial
    attribute is not used here for simplicity -- callers should catch and
    decide whether to proceed with fewer years).
    """
    query = ticker or company
    if not query:
        raise FetchError("Provide --company or --ticker for multi-year fetch")
    match = resolve_company(query)
    reports = find_annual_reports(match["url"], limit=years)
    if len(reports) < years:
        raise FetchError(
            f"Only found {len(reports)} of the requested {years} annual reports "
            f"for '{query}' on screener.in."
        )
    results = []
    for report in reports:
        year_label = re.search(r"(\d{4})", report.label)
        folder = year_label.group(1) if year_label else report.label.replace(" ", "_")
        dest = out_dir / folder / "annual_report.pdf"
        if not dest.exists():
            download_pdf(report.pdf_url, dest)
        results.append((report.label, dest))
    return results
