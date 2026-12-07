"""CLI for the full analysis pipeline (financial-table extraction, red-flag
scan, sentiment ensemble, RAG Q&A) in single-report, multi-year or
peer-comparison mode.

`src/pipeline.py` remains the original, lighter-weight Q&A-only CLI from the
first version of this project -- it still works unchanged. This module is
the Phase 2 feature set, layered on top via `src/analysis.py`.

Examples:
    python -m src.cli_analyze --mode single --company "TVS Motor Company" \\
        --question "What are the key risk factors?"

    python -m src.cli_analyze --mode multiyear --ticker TVSMOTOR --years 2

    python -m src.cli_analyze --mode peer --company "TVS Motor Company" --num-peers 2

    python -m src.cli_analyze --mode model --company "TVS Motor Company" --num-peers 2

`--mode model` builds the linked 3-statement + DCF + comps + sensitivity +
dashboard workbook (src/financial_model.py via src/build_model.py). It needs
no LLM at all -- table extraction uses the same local Table Transformer as
the other modes, and the model itself is pure openpyxl formula-writing.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from .analysis import analyze_report
from .build_model import build_model_for_company
from .fetch import FetchError, fetch_annual_report
from .multiyear import format_multiyear_markdown, run_multiyear_analysis
from .peers import format_peer_comparison_markdown, run_peer_comparison
from .research_note import build_research_note_markdown, build_research_note_xlsx
from .tables import save_tables_xlsx

DATA_DIR = Path(__file__).resolve().parent.parent / "data"


def slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--mode", choices=["single", "multiyear", "peer", "model"], default="single")
    parser.add_argument("--latest-fy", type=int, help="Model mode: the latest actual fiscal year (e.g. 2026). Default: inferred from today's date (Apr-Mar FY).")
    parser.add_argument("--company", help="Company name, e.g. 'TVS Motor Company'")
    parser.add_argument("--ticker", help="NSE/BSE ticker, e.g. 'TVSMOTOR'")
    parser.add_argument("--local-file", help="Path to a local annual report PDF (single mode only)")
    parser.add_argument("--question", help="Optional natural-language question")
    parser.add_argument("--years", type=int, default=2, help="Multi-year mode: how many filings to fetch")
    parser.add_argument("--num-peers", type=int, default=2, help="Peer mode: how many peers to compare against")
    parser.add_argument("--top-k", type=int, default=8)
    parser.add_argument("--out-dir", default="output")
    args = parser.parse_args(argv)

    if not (args.company or args.ticker or args.local_file):
        parser.error("one of --company, --ticker, or --local-file is required")
    if args.mode != "single" and args.local_file:
        parser.error("--local-file is only supported in --mode single (multi-year/peer modes auto-fetch)")

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    try:
        if args.mode == "single":
            query = args.ticker or args.company
            slug = slugify(query) if query else Path(args.local_file).stem
            pdf_path = DATA_DIR / slug / "annual_report.pdf"
            if not pdf_path.exists():
                print(f"[fetch] locating annual report for '{query or args.local_file}'...", file=sys.stderr)
                fetch_annual_report(
                    out_path=pdf_path, company=args.company, ticker=args.ticker, local_file=args.local_file
                )
            label = args.company or args.ticker or slug
            print("[analysis] running tables / red-flags / sentiment / RAG (this is the slow part)...", file=sys.stderr)
            analysis = analyze_report(pdf_path, label=label, question=args.question, top_k=args.top_k)

            md = build_research_note_markdown(analysis)
            (out_dir / "research_note.md").write_text(md, encoding="utf-8")
            build_research_note_xlsx(analysis, out_dir / "research_note.xlsx")
            if analysis.tables:
                save_tables_xlsx(analysis.tables, out_dir / "financial_tables.xlsx")
            else:
                print("[tables] no financial-statement tables were detected in this PDF", file=sys.stderr)
            print("\n" + md)

        elif args.mode == "multiyear":
            query = args.ticker or args.company
            print(f"[fetch] fetching {args.years} years of filings for '{query}'...", file=sys.stderr)
            result = run_multiyear_analysis(
                DATA_DIR, company=args.company, ticker=args.ticker, years=args.years,
                question=args.question, top_k=args.top_k,
            )
            md = format_multiyear_markdown(result)
            (out_dir / "multiyear.md").write_text(md, encoding="utf-8")
            print("\n" + md)

        elif args.mode == "peer":
            query = args.ticker or args.company
            print(f"[fetch] discovering peers for '{query}'...", file=sys.stderr)
            result = run_peer_comparison(
                DATA_DIR, company=args.company, ticker=args.ticker, num_peers=args.num_peers,
                question=args.question, top_k=args.top_k,
            )
            md = format_peer_comparison_markdown(result)
            (out_dir / "peer_comparison.md").write_text(md, encoding="utf-8")
            print("\n" + md)

        elif args.mode == "model":
            query = args.ticker or args.company
            print(f"[build_model] building financial model for '{query}'...", file=sys.stderr)
            model_path = build_model_for_company(
                company=args.company, ticker=args.ticker, num_peers=args.num_peers,
                latest_fy=args.latest_fy, out_dir=out_dir,
            )
            print(f"\nFinancial model written to: {model_path}")

    except FetchError as exc:
        print(f"[fetch] FAILED: {exc}", file=sys.stderr)
        raise SystemExit(2) from exc


if __name__ == "__main__":
    main()
