"""End-to-end CLI: fetch -> parse/chunk -> embed/index -> retrieve -> generate.

Examples:
    python -m src.pipeline --company "TVS Motor Company" \\
        --question "What are the key risk factors mentioned in the report?"

    python -m src.pipeline --ticker TVSMOTOR --question "..." --rebuild-index

    python -m src.pipeline --local-file ./my_report.pdf --question "..." \\
        --company "My Company"
"""
from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path

from .embed_index import build_index, index_exists, load_index, save_index
from .fetch import FetchError, fetch_annual_report
from .generate import DEFAULT_LLM_FILE, DEFAULT_LLM_REPO, build_prompt, download_llm, generate_answer, load_llm
from .parse import parse_pdf_to_chunks
from .retrieve import retrieve

DATA_DIR = Path(__file__).resolve().parent.parent / "data"


def slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


def _peak_memory_mb() -> float | None:
    try:
        import psutil

        return psutil.Process().memory_info().rss / 1e6
    except Exception:
        return None


def run(args: argparse.Namespace) -> dict:
    timings = {}
    t0 = time.time()

    slug = slugify(args.ticker or args.company or Path(args.local_file).stem)
    company_dir = DATA_DIR / slug
    pdf_path = company_dir / "annual_report.pdf"
    index_dir = company_dir / "index"

    if args.rebuild_index or not index_exists(index_dir):
        t_fetch0 = time.time()
        if not pdf_path.exists() or args.refetch:
            print(f"[fetch] locating annual report for '{args.company or args.ticker}'...", file=sys.stderr)
            try:
                fetch_annual_report(
                    out_path=pdf_path,
                    company=args.company,
                    ticker=args.ticker,
                    pdf_url=args.pdf_url,
                    local_file=args.local_file,
                )
            except FetchError as exc:
                print(f"[fetch] FAILED: {exc}", file=sys.stderr)
                raise SystemExit(2) from exc
            print(f"[fetch] saved {pdf_path} ({pdf_path.stat().st_size/1e6:.1f} MB)", file=sys.stderr)
        else:
            print(f"[fetch] using cached PDF at {pdf_path}", file=sys.stderr)
        timings["fetch_s"] = time.time() - t_fetch0

        t_parse0 = time.time()
        print("[parse] extracting text and chunking...", file=sys.stderr)
        chunks = parse_pdf_to_chunks(pdf_path)
        print(f"[parse] {len(chunks)} chunks", file=sys.stderr)
        timings["parse_s"] = time.time() - t_parse0

        t_embed0 = time.time()
        print("[embed] embedding chunks and building FAISS index...", file=sys.stderr)
        index = build_index(chunks)
        save_index(index, chunks, index_dir)
        timings["embed_index_s"] = time.time() - t_embed0
    else:
        print(f"[index] loading cached index from {index_dir}", file=sys.stderr)
        index, chunks = load_index(index_dir)
        timings["fetch_s"] = timings["parse_s"] = timings["embed_index_s"] = 0.0

    t_retrieve0 = time.time()
    retrieved = retrieve(args.question, index, chunks, top_k=args.top_k)
    timings["retrieve_s"] = time.time() - t_retrieve0

    t_llm_load0 = time.time()
    print(f"[llm] ensuring model {args.llm_repo}/{args.llm_file} is downloaded...", file=sys.stderr)
    model_path = download_llm(args.llm_repo, args.llm_file)
    llm = load_llm(model_path)
    timings["llm_load_s"] = time.time() - t_llm_load0

    t_gen0 = time.time()
    prompt = build_prompt(args.question, retrieved)
    print("[generate] running inference...", file=sys.stderr)
    answer = generate_answer(llm, prompt, max_tokens=args.max_tokens)
    timings["generate_s"] = time.time() - t_gen0

    timings["total_s"] = time.time() - t0
    peak_mb = _peak_memory_mb()

    result = {
        "company": args.company or args.ticker,
        "question": args.question,
        "answer": answer,
        "sources": [
            {
                "page_start": r.chunk.page_start,
                "page_end": r.chunk.page_end,
                "score": round(r.score, 4),
                "excerpt": r.chunk.text[:500],
            }
            for r in retrieved
        ],
        "timings_seconds": {k: round(v, 2) for k, v in timings.items()},
        "peak_memory_mb": round(peak_mb, 1) if peak_mb else None,
    }
    return result


def format_markdown(result: dict) -> str:
    lines = [
        f"# Research answer: {result['company']}",
        "",
        f"**Question:** {result['question']}",
        "",
        "## Answer",
        "",
        result["answer"],
        "",
        "## Cited source passages",
        "",
    ]
    for s in result["sources"]:
        page_label = f"p. {s['page_start']}" if s["page_start"] == s["page_end"] else f"pp. {s['page_start']}-{s['page_end']}"
        lines.append(f"### {page_label} (similarity {s['score']})")
        lines.append("")
        lines.append(f"> {s['excerpt'].replace(chr(10), ' ')}...")
        lines.append("")
    lines.append("## Performance")
    lines.append("")
    for k, v in result["timings_seconds"].items():
        lines.append(f"- {k}: {v}s")
    lines.append(f"- peak_memory_mb: {result['peak_memory_mb']}")
    return "\n".join(lines)


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--company", help="Company name, e.g. 'TVS Motor Company'")
    parser.add_argument("--ticker", help="NSE/BSE ticker, e.g. 'TVSMOTOR'")
    parser.add_argument("--pdf-url", help="Direct URL to an annual report PDF (bypasses auto-fetch)")
    parser.add_argument("--local-file", help="Path to a local annual report PDF (bypasses auto-fetch)")
    parser.add_argument("--question", required=True, help="Natural-language question about the report")
    parser.add_argument("--top-k", type=int, default=8)
    parser.add_argument("--max-tokens", type=int, default=512)
    parser.add_argument("--rebuild-index", action="store_true", help="Force re-parsing/re-embedding even if a cached index exists")
    parser.add_argument("--refetch", action="store_true", help="Force re-downloading the PDF even if cached")
    parser.add_argument("--llm-repo", default=DEFAULT_LLM_REPO)
    parser.add_argument("--llm-file", default=DEFAULT_LLM_FILE)
    parser.add_argument("--out", help="Write the formatted answer as Markdown to this path")
    args = parser.parse_args(argv)

    if not (args.company or args.ticker or args.local_file):
        parser.error("one of --company, --ticker, or --local-file is required")
    if args.pdf_url and not (args.company or args.ticker):
        parser.error("--pdf-url also requires --company or --ticker (used to name the cache folder)")

    result = run(args)
    md = format_markdown(result)
    print("\n" + md)
    if args.out:
        Path(args.out).parent.mkdir(parents=True, exist_ok=True)
        Path(args.out).write_text(md, encoding="utf-8")
        print(f"\n[output] written to {args.out}", file=sys.stderr)


if __name__ == "__main__":
    main()
