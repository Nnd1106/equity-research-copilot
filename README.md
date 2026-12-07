# Equity Research Copilot

A free, fully open-source RAG (retrieval-augmented generation) assistant for
reading Indian-listed (NSE/BSE) companies' annual reports. Give it a company
name or ticker and a question, and it will:

1. **Fetch** the company's latest annual report PDF automatically.
2. **Parse & chunk** the report text, tracking page numbers.
3. **Embed & index** the chunks locally with FAISS.
4. **Retrieve** the passages most relevant to your question.
5. **Generate** a grounded answer with a small open-source LLM, citing the
   page number(s) it used — no hallucinated answers, no paid APIs, no API
   keys.

Runs entirely on free infrastructure: your own machine, or GitHub Actions'
free hosted runners (works on a public repo's unlimited free minutes).

## How it works

| Stage | What it does | Tech |
|---|---|---|
| Fetch | Resolves company name/ticker → downloads the latest annual report PDF | `screener.in` public search + BSE-hosted static PDF |
| Parse | Extracts text per page, splits into ~750-token overlapping chunks | `pypdf` |
| Embed | Embeds each chunk | `BAAI/bge-small-en-v1.5` (sentence-transformers, ~130MB) |
| Index | Stores embeddings for similarity search | FAISS (CPU, `IndexFlatIP`) |
| Retrieve | Finds the top-k most relevant chunks for a question | cosine similarity |
| Generate | Answers using only the retrieved text, citing page numbers | Qwen2.5-3B-Instruct, GGUF, Q4_K_M quant, via `llama-cpp-python` |

Every model is free, open-weight, and pulled anonymously from Hugging Face —
no API key, no account, no paid tier anywhere in the pipeline.

## Why this fetch strategy (and where it will/won't work)

NSE's and BSE's own websites sit behind aggressive bot protection: a plain
HTTP request to `nseindia.com` returns **HTTP 403** from any non-browser
client, and BSE's internal AJAX APIs (`api.bseindia.com`) return
**"Access Denied"** the same way. Scripting around that kind of block isn't
something this project attempts.

Instead, `src/fetch.py` uses **screener.in**, a free public aggregator that
already resolves company names/tickers to NSE/BSE filings and republishes
direct links to the actual PDFs hosted on `bseindia.com` (which *does* serve
plain file downloads over a normal HTTP GET — these are public documents,
not behind the bot wall). Concretely:

1. `GET https://www.screener.in/api/company/search/?q=<name-or-ticker>` → resolves to a company page slug.
2. `GET https://www.screener.in/company/<SLUG>/consolidated/` → parse the "Annual reports" section, which lists filings newest-first.
3. Download the first (most recent) PDF link directly.

**Reliable for:** virtually any main-board NSE/BSE-listed company — large,
mid, or small cap — since screener.in covers the whole main board. This is
what was tested end-to-end (TVS Motor Company, NSE: TVSMOTOR).

**Will not work for:**
- Companies not covered by screener.in (very thinly-traded SME-board
  listings, recently delisted companies, or non-Indian companies).
- Companies whose annual report is only on their own investor-relations
  page in a non-standard place (no generalized scraper for arbitrary IR
  sites is attempted — there's no standard layout to target).
- Scanned/image-only PDFs (no OCR step is included; `pypdf` needs
  machine-readable text).

**When auto-fetch fails**, it raises a clear error explaining what was
tried and why it didn't work — it does not fail silently. Use one of the
manual overrides instead:

```bash
python -m src.pipeline --company "Some Company" --pdf-url "https://.../report.pdf" --question "..."
python -m src.pipeline --company "Some Company" --local-file "./report.pdf" --question "..."
```

## Model choice and the CPU trade-off (read this before trusting answers)

**Embeddings:** `BAAI/bge-small-en-v1.5` — 130MB, fast on CPU, good quality
for English financial text. No real trade-off here; small embedding models
are genuinely sufficient for retrieval.

**LLM: Qwen2.5-3B-Instruct, Q4_K_M GGUF quantization (~2.1GB on disk).**
This is the realistic ceiling for quality on a free, 2-core, ~7GB-RAM,
no-GPU GitHub Actions runner. Benchmarked numbers from an actual GitHub
Actions run (not a local guess) are below.

**Honest limitation:** a 3B-parameter model, quantized to 4 bits, run on
2 CPU cores, is noticeably weaker than a frontier LLM. In testing it:
- Reliably extracts and summarizes facts that are explicitly stated in the
  retrieved passages (risk factors, numeric metrics, named items).
- Sometimes produces answers that are a bit generic/repetitive when the
  question requires synthesizing across several non-adjacent passages
  (e.g. "what did management say about margins *next year*" requires
  connecting MD&A commentary scattered across a few pages — retrieval
  quality matters more than LLM reasoning here).
- Citation discipline (page numbers) is good when explicitly instructed
  in the prompt, as implemented here, but is not independently verified
  token-by-token — treat citations as "this is roughly where the answer
  came from," not a formally guaranteed quote match.

**If you need materially better answers** and are willing to leave the
"100% free, CPU-only, GitHub Actions" constraint: the straightforward
upgrade path is a larger open model (Qwen2.5-14B or similar) on a machine
with a GPU, or swapping `generate.py` to call a real API (OpenAI/Anthropic/
etc.) — at that point it's no longer free/keyless, which is why this repo
doesn't do it by default. `--llm-repo` / `--llm-file` let you swap in any
other GGUF model from Hugging Face without touching code, if you want to
experiment with that trade-off yourself (e.g. a 1.5B model for more speed,
or a 7B model if your runner/machine has more RAM and you can tolerate a
slower run — GitHub Actions' 6-hour job limit leaves a lot of headroom).

## Setup (local)

```bash
git clone <this-repo>
cd equity-research-copilot
pip install -r requirements.txt
pip install llama-cpp-python --extra-index-url https://abetlen.github.io/llama-cpp-python/whl/cpu
```

(`llama-cpp-python` has no plain wheel on PyPI — it would otherwise build
from source, which is slow and, on Windows, can fail due to path-length
limits in its vendored `llama.cpp` source tree. The command above installs
a prebuilt CPU wheel instead, and is what the CI workflow does too.)

## Running locally

```bash
python -m src.pipeline --company "TVS Motor Company" \
  --question "What are the key risk factors mentioned in the report?"
```

Other flags:
- `--ticker TVSMOTOR` instead of `--company`
- `--pdf-url <url>` / `--local-file <path>` to bypass auto-fetch
- `--rebuild-index` to force re-parsing/re-embedding (otherwise a cached
  index under `data/<company-slug>/index/` is reused)
- `--top-k 5` number of retrieved passages
- `--out answer.md` to write the formatted answer+citations to a file
- `--llm-repo` / `--llm-file` to use a different GGUF model from Hugging Face

The first run downloads the embedding model (~130MB) and the LLM
(~2.1GB) to the Hugging Face cache (`~/.cache/huggingface`); subsequent
runs reuse the cache.

## Running on GitHub Actions (no local machine needed)

1. Go to the **Actions** tab → **Annual Report Research** workflow →
   **Run workflow**.
2. Fill in `company` (or `ticker`), and your `question`.
3. Wait for the run to finish (first run is slower — it downloads the LLM
   and embedding model fresh; the workflow caches both under
   `~/.cache/huggingface` for faster subsequent runs).
4. Download the **research-answer** artifact from the finished run — it's
   a Markdown file with the answer, the cited source passages, and
   performance stats (timing + peak memory) for that run.

## Benchmark: actual GitHub Actions free-runner numbers

<!-- BENCHMARK_RESULTS -->

## Known limitations (summary)

- Auto-fetch depends on screener.in's public pages; if that layout changes
  or a company isn't covered, use `--pdf-url`/`--local-file`.
- No OCR — scanned/image-only annual reports won't parse.
- The 3B-parameter CPU LLM can answer direct factual questions well but is
  not a substitute for professional judgment on nuanced/synthesis-heavy
  questions. Always check the cited page(s).
- This is a research-reading aid, not investment advice.

## Repo layout

```
src/
  fetch.py        # company -> annual report PDF
  parse.py        # PDF -> page-tracked chunks
  embed_index.py  # chunks -> FAISS index (bge-small-en-v1.5)
  retrieve.py     # question -> top-k relevant chunks
  generate.py     # chunks + question -> grounded answer (Qwen2.5-3B GGUF)
  pipeline.py     # CLI wiring all of the above together
.github/workflows/research.yml   # workflow_dispatch pipeline runner
```
