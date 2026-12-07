"""Full single-report analysis: ties together parsing, tables, red flags,
sentiment, and RAG question-answering for one annual report PDF.

Memory discipline matters here more than in the original single-purpose RAG
pipeline: on a free CPU runner with ~7GB RAM, the LLM alone peaks around
4-5GB (see README benchmark). Table Transformer (~250MB) and the FinBERT +
ModernBERT sentiment ensemble (~800MB) are loaded, used, and explicitly
unloaded (`del` + `gc.collect()`) *before* the LLM loads, rather than holding
every model in memory at once -- this keeps peak RSS close to what the
original pipeline already measured, at the cost of doing stages serially
instead of in parallel.
"""
from __future__ import annotations

import gc
import time
from dataclasses import dataclass, field
from pathlib import Path

from .embed_index import build_index
from .generate import build_prompt, download_llm, generate_answer, load_llm
from .parse import chunk_pages, extract_pages
from .redflags import scan_red_flags
from .retrieve import retrieve
from .sentiment import EnsembleFinancialSentiment, find_mda_chunks, summarize_results
from .tables import TableExtractor, find_candidate_pages

RISK_QUERY = "What are the key risk factors mentioned in the report?"


@dataclass
class ReportAnalysis:
    pdf_path: Path
    label: str  # e.g. "TVS Motor Company -- Annual Report 2026"
    num_chunks: int = 0
    red_flags: dict = field(default_factory=dict)
    tables: list = field(default_factory=list)
    sentiment_results: list = field(default_factory=list)
    sentiment_summary: dict = field(default_factory=dict)
    risk_answer: str = ""
    risk_sources: list = field(default_factory=list)
    qa_answer: str | None = None
    qa_sources: list = field(default_factory=list)
    timings: dict = field(default_factory=dict)


def analyze_report(
    pdf_path: Path,
    label: str,
    question: str | None = None,
    include_tables: bool = True,
    include_sentiment: bool = True,
    include_red_flags: bool = True,
    top_k: int = 8,
) -> ReportAnalysis:
    result = ReportAnalysis(pdf_path=pdf_path, label=label)
    t0 = time.time()

    pages = extract_pages(pdf_path)
    chunks = chunk_pages(pages)
    result.num_chunks = len(chunks)
    index = build_index(chunks)
    result.timings["parse_embed_s"] = round(time.time() - t0, 2)

    if include_red_flags:
        t1 = time.time()
        result.red_flags = scan_red_flags(index, chunks)
        result.timings["red_flags_s"] = round(time.time() - t1, 2)

    if include_tables:
        t1 = time.time()
        candidates = find_candidate_pages(pages)
        if candidates:
            extractor = TableExtractor()
            result.tables = extractor.extract_all(pdf_path, pages)
            extractor.unload()
        del candidates
        gc.collect()
        result.timings["tables_s"] = round(time.time() - t1, 2)

    if include_sentiment:
        t1 = time.time()
        mda_chunks = find_mda_chunks(chunks)
        if mda_chunks:
            analyzer = EnsembleFinancialSentiment()
            result.sentiment_results = analyzer.analyze_many(mda_chunks)
            analyzer.unload()
        result.sentiment_summary = summarize_results(result.sentiment_results)
        result.timings["sentiment_s"] = round(time.time() - t1, 2)

    # RAG stage last: loads the biggest model (the LLM), after everything
    # else has already been unloaded.
    t1 = time.time()
    risk_retrieved = retrieve(RISK_QUERY, index, chunks, top_k=top_k)
    model_path = download_llm()
    llm = load_llm(model_path)

    risk_prompt = build_prompt(RISK_QUERY, risk_retrieved)
    result.risk_answer = generate_answer(llm, risk_prompt, max_tokens=400)
    result.risk_sources = risk_retrieved

    if question:
        qa_retrieved = retrieve(question, index, chunks, top_k=top_k)
        qa_prompt = build_prompt(question, qa_retrieved)
        result.qa_answer = generate_answer(llm, qa_prompt, max_tokens=400)
        result.qa_sources = qa_retrieved

    result.timings["qa_s"] = round(time.time() - t1, 2)
    result.timings["total_s"] = round(time.time() - t0, 2)
    return result
