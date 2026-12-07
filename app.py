"""Gradio app for the Equity Research Copilot -- deploy this as a Hugging
Face Space (CPU, free tier). See DEPLOY_SPACE.md for the exact push steps.

Supports the same modes as `src/cli_analyze.py` (single report, multi-year,
peer comparison, and the financial model + DCF builder), reusing all the
same Phase 1/2/3 modules -- nothing here is reimplemented, this is just a
UI on top of them.

Honest expectation-setting: the full analysis (table extraction + red-flag
scan + sentiment ensemble + LLM risk/Q&A) is CPU-heavy. On a free CPU Space
a single report can take several minutes end-to-end; multi-year and peer
modes repeat it 2-3x. The progress bar below is real progress, not a hang.
"""
from __future__ import annotations

import re
import traceback
from pathlib import Path

import gradio as gr

from src.analysis import analyze_report
from src.build_model import build_model_for_company
from src.fetch import FetchError, fetch_annual_report
from src.multiyear import format_multiyear_markdown, run_multiyear_analysis
from src.peers import format_peer_comparison_markdown, run_peer_comparison
from src.research_note import build_research_note_markdown, build_research_note_xlsx
from src.tables import save_tables_xlsx

DATA_DIR = Path(__file__).resolve().parent / "data"
OUT_DIR = Path(__file__).resolve().parent / "output"

FETCH_LIMITATION_NOTE = (
    "This tool auto-fetches annual reports via screener.in, which reliably "
    "covers main-board NSE/BSE-listed companies. It will fail for small-cap "
    "or obscure tickers, or ones screener.in does not list -- there is no "
    "manual-PDF-upload option in this Space (the command-line version in "
    "the GitHub repo supports `--pdf-url` / `--local-file` for that)."
)


def slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


def run_analysis(company_or_ticker: str, mode: str, question: str, years: float, num_peers: float, progress=gr.Progress()):
    if not company_or_ticker or not company_or_ticker.strip():
        return "Please enter a company name or NSE/BSE ticker.", []

    company_or_ticker = company_or_ticker.strip()
    question = question.strip() if question and question.strip() else None
    OUT_DIR.mkdir(exist_ok=True)
    files: list[str] = []

    try:
        if mode == "Single report":
            progress(0.05, desc="Fetching annual report...")
            slug = slugify(company_or_ticker)
            pdf_path = DATA_DIR / slug / "annual_report.pdf"
            if not pdf_path.exists():
                fetch_annual_report(pdf_path, company=company_or_ticker)

            progress(0.2, desc="Extracting tables, scanning red flags, scoring sentiment, "
                               "then running the LLM (this is the slow part -- several minutes on free CPU)...")
            analysis = analyze_report(pdf_path, label=company_or_ticker, question=question)

            progress(0.9, desc="Building research note...")
            md = build_research_note_markdown(analysis)
            note_path = OUT_DIR / f"{slug}_research_note.xlsx"
            build_research_note_xlsx(analysis, note_path)
            files.append(str(note_path))
            if analysis.tables:
                tables_path = OUT_DIR / f"{slug}_financial_tables.xlsx"
                save_tables_xlsx(analysis.tables, tables_path)
                files.append(str(tables_path))
            progress(1.0, desc="Done.")
            return md, files

        elif mode == "Multi-year (YoY)":
            progress(0.05, desc=f"Fetching {int(years)} years of filings...")
            result = run_multiyear_analysis(
                DATA_DIR, company=company_or_ticker, years=int(years), question=question
            )
            progress(0.9, desc="Formatting multi-year summary...")
            md = format_multiyear_markdown(result)
            md_path = OUT_DIR / f"{slugify(company_or_ticker)}_multiyear.md"
            md_path.write_text(md, encoding="utf-8")
            files.append(str(md_path))
            progress(1.0, desc="Done.")
            return md, files

        elif mode == "Peer comparison":
            progress(0.05, desc="Discovering sector peers and fetching filings...")
            result = run_peer_comparison(
                DATA_DIR, company=company_or_ticker, num_peers=int(num_peers), question=question
            )
            progress(0.9, desc="Formatting peer comparison...")
            md = format_peer_comparison_markdown(result)
            md_path = OUT_DIR / f"{slugify(company_or_ticker)}_peers.md"
            md_path.write_text(md, encoding="utf-8")
            files.append(str(md_path))
            progress(1.0, desc="Done.")
            return md, files

        elif mode == "Financial model (DCF + comps)":
            progress(0.05, desc="Fetching report, extracting tables, pulling peer multiples...")
            model_path = build_model_for_company(
                company=company_or_ticker, num_peers=int(num_peers), out_dir=OUT_DIR,
            )
            progress(0.95, desc="Model built.")
            md = (f"**Financial model built:** linked 3-statement model, DCF (Gordon growth + exit "
                  f"multiple), peer comps, sensitivity grids, and a chart dashboard -- all in "
                  f"`{Path(model_path).name}`. No LLM was used to build this; download it and open "
                  f"in Excel/LibreOffice/Google Sheets to see the live formulas.")
            progress(1.0, desc="Done.")
            return md, [str(model_path)]

        else:
            return f"Unknown mode: {mode}", []

    except FetchError as exc:
        return f"**Could not fetch the annual report automatically.**\n\n{exc}\n\n{FETCH_LIMITATION_NOTE}", []
    except Exception as exc:
        traceback.print_exc()
        return (f"**Something went wrong:** `{exc}`\n\n"
                f"See the GitHub repo's README for known limitations of the free/CPU-only pipeline."), []


with gr.Blocks(title="Equity Research Copilot") as demo:
    gr.Markdown(
        "# Equity Research Copilot\n"
        "Free, open-source RAG research assistant for **NSE/BSE-listed Indian companies**. "
        "Auto-fetches the annual report, extracts financial-statement tables, scans for "
        "forensic/red-flag language, scores MD&A sentiment, and answers your questions with "
        "page-cited answers -- all with free, open-weight models (no API keys, no paid services).\n\n"
        f"> ⚠ **{FETCH_LIMITATION_NOTE}**\n\n"
        "> ⚠ **This is slow on a free CPU Space.** A single report can take several minutes "
        "end-to-end; multi-year and peer-comparison modes repeat the analysis 2-3x. If you'd "
        "rather run this headless/on a schedule, see the GitHub Actions workflows in the repo."
    )
    with gr.Row():
        company = gr.Textbox(label="Company name or NSE/BSE ticker", placeholder="e.g. TVS Motor Company, or TVSMOTOR", scale=2)
        mode = gr.Radio(
            ["Single report", "Multi-year (YoY)", "Peer comparison", "Financial model (DCF + comps)"],
            value="Single report", label="Mode", scale=2,
        )
    with gr.Row():
        years = gr.Slider(2, 3, value=2, step=1, label="Years to fetch (multi-year mode only)")
        num_peers = gr.Slider(1, 3, value=2, step=1, label="Number of peers (peer-comparison mode only)")
    question = gr.Textbox(label="Question (optional)", placeholder="e.g. What is the company's EBITDA margin and how did it change?")
    run_btn = gr.Button("Run analysis", variant="primary")

    output_md = gr.Markdown(label="Result")
    output_files = gr.Files(label="Downloads (research note / financial tables / full report)")

    run_btn.click(
        run_analysis,
        inputs=[company, mode, question, years, num_peers],
        outputs=[output_md, output_files],
    )

    gr.Examples(
        examples=[
            ["TVS Motor Company", "Single report", "What are the key risk factors mentioned in the report?", 2, 2],
            ["TVS Motor Company", "Peer comparison", "", 2, 2],
            ["TVS Motor Company", "Financial model (DCF + comps)", "", 2, 2],
        ],
        inputs=[company, mode, question, years, num_peers],
    )

if __name__ == "__main__":
    demo.queue().launch()
