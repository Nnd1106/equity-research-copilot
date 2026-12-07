"""Auto-generated one-page equity research note: assembles key financials,
top risks, sentiment/tone, and red flags from a ReportAnalysis (or a
multi-year / peer-comparison result) into one clean summary, styled like a
real research-desk note rather than a dump of raw tool output.

Two output formats are produced from the same data: a Markdown note (for
GitHub Actions artifacts / quick reading) and a styled one-page .xlsx (for
the Hugging Face Space download and anyone who wants a shareable file).
"""
from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .analysis import ReportAnalysis
from .multiyear import extract_key_metrics

HEADER_FILL = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
SECTION_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
FLAG_FILL = PatternFill(start_color="FCE4E4", end_color="FCE4E4", fill_type="solid")
OK_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")


def _summarize_red_flags(red_flags: dict) -> tuple[int, list[str]]:
    total_hits = 0
    flagged_categories = []
    for cat, hits in red_flags.items():
        if hits:
            total_hits += len(hits)
            flagged_categories.append(cat.replace("_", " "))
    return total_hits, flagged_categories


def build_research_note_markdown(analysis: ReportAnalysis) -> str:
    lines = [f"# Equity Research Note -- {analysis.label}", ""]
    lines.append(f"_Auto-generated from the company's own annual report. Not investment advice -- "
                 f"verify all figures against the source PDF before relying on them._")
    lines.append("")

    lines.append("## Key financials (read directly from the report's own tables)")
    metrics = extract_key_metrics(analysis.tables)
    if metrics:
        for label, info in metrics.items():
            lines.append(f"- **{label.title()}** ({info['statement']}, p.{info['page']}): {info['row']}")
    else:
        lines.append("_No key line items could be extracted from this report's tables -- "
                      "see the full financial_tables.xlsx for whatever was extracted, or "
                      "read the source PDF directly._")
    lines.append("")

    lines.append("## Sentiment read (MD&A / outlook)")
    s = analysis.sentiment_summary
    if s:
        lines.append(
            f"**{s.get('overall_tone', 'n/a')}** -- avg net score {s.get('avg_net_score', 0):+.3f} "
            f"across {s.get('n', 0)} MD&A/outlook excerpts "
            f"({s.get('positive', 0)} positive / {s.get('negative', 0)} negative / {s.get('neutral', 0)} neutral)."
        )
    else:
        lines.append("_No MD&A/outlook section was found to score._")
    lines.append("")

    lines.append("## Top risk factors (per the report, LLM-summarized with page citations)")
    lines.append(analysis.risk_answer or "_(not generated)_")
    lines.append("")

    lines.append("## Forensic / red-flag screen")
    total_hits, flagged = _summarize_red_flags(analysis.red_flags)
    if total_hits == 0:
        lines.append("No category in the automated screen returned a match. This is a lightweight "
                      "screen, not a substitute for reading the full notes to accounts.")
    else:
        lines.append(f"{total_hits} passage(s) flagged across: {', '.join(flagged)}. "
                      f"See the full red-flag report for excerpts and per-category caveats -- "
                      f"some matches (e.g. standard going-concern boilerplate) are expected and not "
                      f"themselves concerning.")
    lines.append("")

    if analysis.qa_answer:
        lines.append("## Specific question asked")
        lines.append(analysis.qa_answer)
        lines.append("")

    lines.append("---")
    lines.append(f"_Chunks indexed: {analysis.num_chunks}. "
                 f"Tables extracted: {len(analysis.tables)}. "
                 f"Timings (s): {analysis.timings}._")
    return "\n".join(lines)


def _style_header(ws, text: str, row: int, span: int):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(bold=True, size=14, color="FFFFFF")
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24


def _style_section(ws, text: str, row: int, span: int):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(bold=True, size=11, color="1F3864")
    cell.fill = SECTION_FILL
    ws.row_dimensions[row].height = 18


def _wrap_text_row(ws, row: int, col: int, span: int, text: str, height: int = 60):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
    cell = ws.cell(row=row, column=col, value=text)
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[row].height = height


def build_research_note_xlsx(analysis: ReportAnalysis, out_path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Research Note"
    span = 6
    for col in range(1, span + 1):
        ws.column_dimensions[get_column_letter(col)].width = 18

    row = 1
    _style_header(ws, f"Equity Research Note -- {analysis.label}", row, span)
    row += 1
    ws.cell(row=row, column=1, value="Auto-generated -- not investment advice. Verify figures against the source PDF.").font = Font(italic=True, size=9)
    row += 2

    _style_section(ws, "Key financials (from the report's own tables)", row, span)
    row += 1
    metrics = extract_key_metrics(analysis.tables)
    if metrics:
        for label, info in metrics.items():
            ws.cell(row=row, column=1, value=label.title()).font = Font(bold=True)
            ws.cell(row=row, column=2, value=f"{info['statement']}, p.{info['page']}")
            ws.cell(row=row, column=3, value=str(info["row"]))
            row += 1
    else:
        _wrap_text_row(ws, row, 1, span, "No key line items could be extracted -- see financial_tables.xlsx.", height=20)
        row += 1
    row += 1

    _style_section(ws, "Sentiment read (MD&A / outlook)", row, span)
    row += 1
    s = analysis.sentiment_summary
    if s:
        tone = s.get("overall_tone", "n/a")
        fill = OK_FILL if tone == "Positive" else (FLAG_FILL if tone == "Negative" else None)
        cell = ws.cell(row=row, column=1, value=tone)
        cell.font = Font(bold=True)
        if fill:
            cell.fill = fill
        ws.cell(row=row, column=2, value=f"avg net score {s.get('avg_net_score', 0):+.3f}")
        ws.cell(row=row, column=3, value=f"{s.get('positive', 0)} pos / {s.get('negative', 0)} neg / {s.get('neutral', 0)} neutral")
    else:
        ws.cell(row=row, column=1, value="No MD&A/outlook section found to score.")
    row += 2

    _style_section(ws, "Top risk factors (LLM-summarized, page-cited)", row, span)
    row += 1
    _wrap_text_row(ws, row, 1, span, analysis.risk_answer or "(not generated)", height=140)
    row += 2

    _style_section(ws, "Forensic / red-flag screen", row, span)
    row += 1
    total_hits, flagged = _summarize_red_flags(analysis.red_flags)
    if total_hits == 0:
        cell = ws.cell(row=row, column=1, value="No category triggered a match.")
        cell.fill = OK_FILL
    else:
        cell = ws.cell(row=row, column=1, value=f"{total_hits} passage(s) flagged: {', '.join(flagged)}")
        cell.fill = FLAG_FILL
        cell.alignment = Alignment(wrap_text=True)
    row += 2

    if analysis.qa_answer:
        _style_section(ws, "Specific question asked", row, span)
        row += 1
        _wrap_text_row(ws, row, 1, span, analysis.qa_answer, height=100)
        row += 2

    ws.cell(row=row, column=1, value=(
        f"Chunks indexed: {analysis.num_chunks}  |  Tables extracted: {len(analysis.tables)}  |  "
        f"Timings (s): {analysis.timings}"
    )).font = Font(size=8, italic=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path
