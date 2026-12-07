"""Load a small quantized open-source LLM (GGUF, via llama-cpp-python) and
generate a grounded answer from retrieved passages.

Model choice: Qwen2.5-3B-Instruct, Q4_K_M GGUF quantization (~2.1GB), pulled
anonymously from Hugging Face (no token, no account needed -- it's a public
repo). This is the model actually benchmarked for RAM/time on a GitHub
Actions free CPU runner; see README for the numbers and the trade-off
discussion if you want to swap in something else.
"""
from __future__ import annotations

import os
from pathlib import Path

from huggingface_hub import hf_hub_download
from llama_cpp import Llama

DEFAULT_LLM_REPO = "Qwen/Qwen2.5-3B-Instruct-GGUF"
DEFAULT_LLM_FILE = "qwen2.5-3b-instruct-q4_k_m.gguf"

SYSTEM_PROMPT = (
    "You are an equity research assistant. Answer the user's question using "
    "ONLY the excerpts from the company's annual report given below. "
    "Every claim you make must be traceable to one of the excerpts. "
    "After each claim, cite its source in the form (p. X) using the page "
    "number given with that excerpt. "
    "If the excerpts do not contain enough information to answer, say so "
    "plainly instead of guessing or using outside knowledge."
)

_llm: Llama | None = None


def download_llm(repo_id: str = DEFAULT_LLM_REPO, filename: str = DEFAULT_LLM_FILE, cache_dir: str | None = None) -> Path:
    path = hf_hub_download(repo_id=repo_id, filename=filename, cache_dir=cache_dir)
    return Path(path)


def load_llm(model_path: Path, n_ctx: int = 8192) -> Llama:
    global _llm
    if _llm is None:
        _llm = Llama(
            model_path=str(model_path),
            n_ctx=n_ctx,
            n_threads=os.cpu_count() or 2,
            verbose=False,
        )
    return _llm


def build_prompt(question: str, retrieved) -> str:
    context_blocks = []
    for r in retrieved:
        c = r.chunk
        page_label = f"p. {c.page_start}" if c.page_start == c.page_end else f"pp. {c.page_start}-{c.page_end}"
        context_blocks.append(f"[Excerpt, {page_label}]\n{c.text}")
    context = "\n\n---\n\n".join(context_blocks)
    return (
        f"{SYSTEM_PROMPT}\n\n"
        f"=== ANNUAL REPORT EXCERPTS ===\n{context}\n=== END EXCERPTS ===\n\n"
        f"Question: {question}\n\nAnswer:"
    )


def generate_answer(llm: Llama, prompt: str, max_tokens: int = 512) -> str:
    # Guard against exceeding the model's context window: llama-cpp-python
    # raises instead of truncating, so clip the prompt ourselves, keeping
    # the end (the question) and trimming from the excerpts in the middle.
    n_ctx = llm.n_ctx()
    budget = n_ctx - max_tokens - 64  # headroom for special/formatting tokens
    tokens = llm.tokenize(prompt.encode("utf-8"))
    if len(tokens) > budget:
        head = tokens[: budget // 2]
        tail = tokens[-(budget - len(head)) :]
        prompt = llm.detokenize(head).decode("utf-8", errors="ignore") + "\n...[truncated]...\n" + llm.detokenize(tail).decode("utf-8", errors="ignore")

    result = llm(
        prompt,
        max_tokens=max_tokens,
        temperature=0.1,
        repeat_penalty=1.3,  # small CPU models can loop on repeated citations otherwise
        frequency_penalty=0.3,
        stop=["Question:", "=== END", "\nUser:", "\nQuestion", "\nClaim:", "\n---"],
    )
    text = result["choices"][0]["text"].strip()
    # Belt-and-suspenders: small models sometimes free-run into a fabricated
    # follow-up Q&A turn even past the stop sequences above (token-boundary
    # misses). Cut at the first sign of that pattern if it slipped through.
    for marker in ("\nUser:", "\nQuestion:", "\nClaim:", "\n\n---", "\nUser "):
        idx = text.find(marker)
        if idx != -1:
            text = text[:idx].strip()
    return text
