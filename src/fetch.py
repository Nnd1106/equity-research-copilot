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


def find_latest_annual_report(screener_slug_url: str) -> ReportMatch:
    """Parse a screener.in company page and return the newest annual report link."""
    candidate_paths = [screener_slug_url]
    if not screener_slug_url.rstrip("/").endswith("consolidated"):
        candidate_paths.append(screener_slug_url.rstrip("/") + "/consolidated/")
    else:
        # also try the standalone page as a fallback
        candidate_paths.append(screener_slug_url.replace("/consolidated/", "/"))

    last_error = None
    for path in candidate_paths:
        url = urljoin(SCREENER_BASE, path)
        resp = _get(url)
        if resp.status_code != 200:
            last_error = f"HTTP {resp.status_code} for {url}"
            continue
        match = _parse_annual_reports_section(resp.text)
        if match:
            return match
        last_error = f"page loaded but no 'Annual reports' section found at {url}"

    raise FetchError(
        "Could not find an annual report link on screener.in "
        f"({screener_slug_url}): {last_error}. The company page may not "
        "publish a standard documents section. Use --pdf-url or "
        "--local-file to supply the report directly."
    )


def _parse_annual_reports_section(html: str) -> ReportMatch | None:
    # Isolate the "documents annual-reports" block to avoid matching
    # unrelated PDF links elsewhere on the page (credit ratings, concalls...).
    section_start = html.find('class="documents annual-reports')
    if section_start == -1:
        return None
    # The block ends at the next sibling "documents" div or a reasonable window.
    window = html[section_start : section_start + 6000]
    # First <a href="...">Annual Report YYYY</a> in the block is the newest.
    link_match = re.search(
        r'<a\s+href="([^"]+)"[^>]*>\s*(Annual Report[^<]*)</a>', window
    )
    if not link_match:
        return None
    pdf_url, label = link_match.group(1), link_match.group(2).strip()
    return ReportMatch(company_name="", screener_slug="", pdf_url=pdf_url, label=label)


def download_pdf(url: str, dest_path: Path) -> Path:
    resp = _get(url, stream=True)
    if resp.status_code != 200:
        raise FetchError(f"Download failed for {url}: HTTP {resp.status_code}")
    content_type = resp.headers.get("Content-Type", "")
    if "pdf" not in content_type.lower() and not url.lower().endswith(".pdf"):
        raise FetchError(
            f"URL did not return a PDF (Content-Type: {content_type or 'unknown'}): {url}"
        )
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = dest_path.with_suffix(dest_path.suffix + ".part")
    with open(tmp_path, "wb") as f:
        for chunk in resp.iter_content(chunk_size=1 << 16):
            f.write(chunk)
    tmp_path.replace(dest_path)
    size_mb = dest_path.stat().st_size / 1e6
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
