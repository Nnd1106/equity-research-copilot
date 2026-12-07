"""Peer / sector comparison mode: given one company, discover 2-3 sector
peers via screener.in's own peer-comparison table, fetch each peer's latest
annual report, and run the same analysis (and optional question) across all
of them side by side.

screener.in's peer grouping is its own industry classification -- a
reasonable free proxy for "sector peers", not guaranteed to match a human
analyst's hand-picked peer set exactly (see fetch.find_peers docstring).
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from .analysis import ReportAnalysis, analyze_report
from .fetch import fetch_from_screener_url, find_peers, resolve_company


@dataclass
class PeerComparisonResult:
    company_query: str
    companies: list = field(default_factory=list)  # [(name, ReportAnalysis), ...], primary company first


def run_peer_comparison(
    data_dir: Path,
    company: str | None = None,
    ticker: str | None = None,
    num_peers: int = 2,
    question: str | None = None,
    top_k: int = 8,
) -> PeerComparisonResult:
    query = ticker or company
    if not query:
        raise ValueError("Provide company or ticker for peer comparison")

    match = resolve_company(query)
    primary_name = match["name"]
    primary_slug = match["url"]

    result = PeerComparisonResult(company_query=query)

    primary_dest = data_dir / _slugify(primary_name) / "annual_report.pdf"
    if not primary_dest.exists():
        fetch_from_screener_url(primary_dest, primary_slug)
    primary_analysis = analyze_report(primary_dest, label=primary_name, question=question, top_k=top_k)
    result.companies.append((primary_name, primary_analysis))

    peers = find_peers(primary_slug, limit=num_peers)
    for peer in peers:
        peer_name = peer["name"]
        peer_dest = data_dir / _slugify(peer_name) / "annual_report.pdf"
        try:
            if not peer_dest.exists():
                fetch_from_screener_url(peer_dest, peer["screener_url"])
            peer_analysis = analyze_report(peer_dest, label=peer_name, question=question, top_k=top_k)
            result.companies.append((peer_name, peer_analysis))
        except Exception as exc:
            # One peer's fetch/analysis failing should not kill the whole
            # comparison -- record it as a skipped peer instead of crashing.
            result.companies.append((peer_name, _failed_analysis(peer_dest, peer_name, exc)))

    return result


def _slugify(name: str) -> str:
    return "".join(c.lower() if c.isalnum() else "-" for c in name).strip("-")


def _failed_analysis(pdf_path: Path, label: str, exc: Exception) -> ReportAnalysis:
    a = ReportAnalysis(pdf_path=pdf_path, label=label)
    a.risk_answer = f"[SKIPPED -- could not fetch/analyze this peer: {exc}]"
    return a


def format_peer_comparison_markdown(result: PeerComparisonResult) -> str:
    lines = [f"# Peer comparison: {result.company_query}", ""]
    names = [name for name, _ in result.companies]
    lines.append(f"Companies compared: {', '.join(names)} (first is the primary company; "
                 f"the rest are screener.in's own industry-classification peers)")
    lines.append("")

    lines.append("## Risk factors, side by side")
    for name, a in result.companies:
        lines.append(f"### {name}")
        lines.append(a.risk_answer or "_(no answer generated)_")
        lines.append("")

    lines.append("## Sentiment (MD&A / outlook), side by side")
    for name, a in result.companies:
        s = a.sentiment_summary
        if s:
            lines.append(
                f"- **{name}**: {s.get('overall_tone', 'n/a')} "
                f"(avg net score {s.get('avg_net_score', 0):+.3f}, "
                f"{s.get('positive', 0)} pos / {s.get('negative', 0)} neg / {s.get('neutral', 0)} neutral)"
            )
        else:
            lines.append(f"- **{name}**: no MD&A/outlook excerpts found")
    lines.append("")

    lines.append("## Red flags, side by side (category: number of hits)")
    all_categories = []
    for _, a in result.companies:
        for cat in a.red_flags:
            if cat not in all_categories:
                all_categories.append(cat)
    for cat in all_categories:
        row = []
        for name, a in result.companies:
            n = len(a.red_flags.get(cat, []))
            row.append(f"{name}: {n}")
        lines.append(f"- **{cat}** -- " + " | ".join(row))
    lines.append("")

    if result.companies and result.companies[0][1].qa_answer:
        primary_name, primary_analysis = result.companies[0]
        lines.append(f"## Question answered (on {primary_name}, the primary company)")
        lines.append(primary_analysis.qa_answer)
        lines.append("")
        for name, a in result.companies[1:]:
            if a.qa_answer:
                lines.append(f"### Same question, {name}")
                lines.append(a.qa_answer)
                lines.append("")

    return "\n".join(lines)
