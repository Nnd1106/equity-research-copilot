"""Multi-year (YoY) analysis mode: fetch the last N annual reports for one
company and run the full single-report analysis (tables, red flags,
sentiment, risk-factor Q&A) on each, then summarize how things changed.

Each Indian annual report's own P&L/Balance Sheet/Cash Flow tables already
show the current and prior year side by side, so `extract_key_metrics` reads
both columns out of the *latest* filing's tables as a quick, free cross-check
-- this does not require fetching the prior year's PDF at all. The explicit
multi-year fetch (separate PDFs per year) is still what drives the real
YoY comparison of red flags, sentiment and risk-factor language, since a
single filing does not restate those in comparative form.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from .analysis import ReportAnalysis, analyze_report
from .fetch import fetch_annual_reports_multi

KEY_ROW_LABELS = [
    "revenue from operations",
    "total income",
    "profit for the year",
    "total assets",
    "total equity",
    "net cash from operating activities",
    "earnings per equity share",
]


@dataclass
class MultiYearResult:
    company_query: str
    years: list = field(default_factory=list)  # [(label, ReportAnalysis), ...] newest first
    key_metrics_latest: dict = field(default_factory=dict)  # from the latest filing's own comparative columns


def extract_key_metrics(tables) -> dict:
    """Scan every extracted table's first column for known line-item labels
    and return {label: [cell values in that row]} -- typically 2-3 numeric
    strings (current year, prior year, sometimes a notes-reference column).
    Best-effort: table extraction is not perfectly reliable (see tables.py
    docstring), so always treat this as a cross-check, not ground truth."""
    found = {}
    for t in tables:
        df = t.dataframe
        if df.empty or df.shape[1] < 2:
            continue
        first_col = df.iloc[:, 0].astype(str).str.lower()
        for label in KEY_ROW_LABELS:
            if label in found:
                continue
            matches = first_col[first_col.str.contains(label, regex=False, na=False)]
            if len(matches):
                row_idx = matches.index[0]
                row_values = df.loc[row_idx].tolist()
                found[label] = {"statement": t.statement_type, "page": t.page, "row": row_values}
    return found


def run_multiyear_analysis(
    data_dir: Path,
    company: str | None = None,
    ticker: str | None = None,
    years: int = 2,
    question: str | None = None,
    top_k: int = 8,
) -> MultiYearResult:
    query = ticker or company or "unknown"
    fetched = fetch_annual_reports_multi(data_dir, years=years, company=company, ticker=ticker)
    result = MultiYearResult(company_query=query)
    for label, pdf_path in fetched:
        analysis = analyze_report(pdf_path, label=label, question=question, top_k=top_k)
        result.years.append((label, analysis))
    if result.years:
        latest_label, latest_analysis = result.years[0]
        result.key_metrics_latest = extract_key_metrics(latest_analysis.tables)
    return result


def format_multiyear_markdown(result: MultiYearResult) -> str:
    lines = [f"# Multi-year analysis: {result.company_query}", ""]

    lines.append("## Sentiment trend (MD&A / outlook), newest first")
    for label, a in result.years:
        s = a.sentiment_summary
        if s:
            lines.append(
                f"- **{label}**: {s.get('overall_tone', 'n/a')} "
                f"(avg net score {s.get('avg_net_score', 0):+.3f}, "
                f"{s.get('positive', 0)} pos / {s.get('negative', 0)} neg / {s.get('neutral', 0)} neutral "
                f"of {s.get('n', 0)} MD&A excerpts)"
            )
        else:
            lines.append(f"- **{label}**: no MD&A/outlook excerpts found")
    lines.append("")

    lines.append("## Red flags trend (category: number of hits), newest first")
    all_categories = []
    for _, a in result.years:
        for cat in a.red_flags:
            if cat not in all_categories:
                all_categories.append(cat)
    for cat in all_categories:
        row = []
        for label, a in result.years:
            n = len(a.red_flags.get(cat, []))
            row.append(f"{label}: {n}")
        lines.append(f"- **{cat}** -- " + " | ".join(row))
    lines.append("")

    lines.append("## Risk-factor answer per year")
    for label, a in result.years:
        lines.append(f"### {label}")
        lines.append(a.risk_answer or "_(no answer generated)_")
        lines.append("")

    if result.key_metrics_latest:
        lines.append("## Key line items read directly from the latest filing's own comparative columns")
        lines.append(
            "_Each Indian annual report already shows the current and prior year "
            "side by side in its own tables -- this is a free, independent "
            "cross-check on top of the separate-filing YoY comparison above. "
            "Table extraction is best-effort (see README); verify against the "
            "source PDF before relying on these numbers._"
        )
        for label, info in result.key_metrics_latest.items():
            lines.append(f"- **{label.title()}** ({info['statement']}, p.{info['page']}): {info['row']}")
        lines.append("")

    if result.years:
        latest_label, latest_analysis = result.years[0]
        if latest_analysis.qa_answer:
            lines.append(f"## Question answered on the latest filing ({latest_label})")
            lines.append(latest_analysis.qa_answer)
            lines.append("")

    return "\n".join(lines)
