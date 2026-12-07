---
title: Equity Research Copilot
emoji: 📊
colorFrom: blue
colorTo: indigo
sdk: gradio
sdk_version: 4.44.1
app_file: app.py
pinned: false
license: mit
---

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

On top of that base pipeline, it also: extracts financial-statement tables
to Excel, scans for forensic/red-flag language, scores MD&A sentiment with
an ensemble of two finance-tuned models, supports multi-year (YoY) and
peer-comparison modes, rolls everything into a one-page research note, and
ships a Gradio UI deployable to a free Hugging Face Space. See
[**Phase 2 features**](#phase-2-features-tables-red-flags-sentiment-multi-year-peer-comparison-research-note-ui)
below.

Runs entirely on free infrastructure: your own machine, GitHub Actions'
free hosted runners (unlimited minutes on a public repo), or a free-tier
Hugging Face Space.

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
```

(`requirements.txt` includes a `--extra-index-url` line pointing at
`llama-cpp-python`'s own prebuilt-wheel index, since it has no plain wheel on
PyPI — building from source is slow and, on Windows, can fail due to
path-length limits in its vendored `llama.cpp` source tree. `pip install -r
requirements.txt` picks up prebuilt CPU wheels automatically; this is also
exactly what the CI workflows and the Hugging Face Space build do.)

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

All numbers below are from real runs of this workflow on a GitHub Actions
`ubuntu-latest` hosted runner (2 cores, ~7GB RAM, no GPU) against TVS Motor
Company's annual report (429 chunks, 20.6MB PDF), with the LLM and embedding
model already warm-cached:

| Question | fetch | parse | embed+index | llm load | generate | **total** | **peak RAM** |
|---|---|---|---|---|---|---|---|
| "What are the key risk factors mentioned in the report?" | 2.3s | 13.7s | 60.0s | 15.4s | 198.2s | **289.6s** | **5,450.9 MB** |
| "Summarize what management said about margins and outlook for the coming year in the MD&A section." | 3.2s | 10.4s | 47.3s | 12.0s | 167.4s | **240.3s** | **5,470.6 MB** |
| "What was the company's revenue from operations and net profit for the most recent financial year?" | 3.9s | 10.6s | 45.4s | 1.3s | 405.7s | **466.9s** | **5,598.4 MB** |
| "What did management say about margins next year?" | 2.2s | 13.8s | 52.5s | 1.4s | 410.7s | **480.6s** | **5,561.1 MB** |

Takeaways:
- **Peak RAM stays around 5.5GB**, comfortably inside the ~7GB free-runner
  budget, with headroom to spare.
- **Total time per question is well under the 6-hour job limit** (under 8
  minutes even for the slowest run) — the free-runner constraint is not a
  real bottleneck here.
- `embed_index_s` includes chunking + embedding the *entire* document, not
  just the question — it's paid once per company (cached under
  `data/<slug>/index/`), not per question, if you ask multiple questions
  against the same report in one run.
- Generate time varies a lot (167s–411s) depending on how much the model
  "has to say" and how many stop-sequence retries happen — not purely a
  function of question complexity.

## Phase 2 features: tables, red flags, sentiment, multi-year, peer comparison, research note, UI

Everything below runs **alongside** the original Q&A pipeline (same fetch,
same FAISS index, same LLM) — nothing from Phase 1 was removed or replaced.
`src/pipeline.py` (quick Q&A only) still works exactly as before; the new
`src/cli_analyze.py` and `app.py` add the full feature set on top via
`src/analysis.py`.

### 1. Financial-statement table extraction

`src/tables.py` detects and extracts Balance Sheet / Profit & Loss / Cash
Flow tables **from the PDF's real text layer** (not OCR): it renders each
candidate page to an image, runs Microsoft's
[Table Transformer](https://github.com/microsoft/table-transformer)
(`microsoft/table-transformer-detection` +
`-structure-recognition`, ~28.8M params each, CPU-friendly) to find the
table and its row/column grid, then maps the PDF's actual word bounding
boxes into that grid — so every number extracted is read directly from the
document, not guessed.

Each table is typed (Balance Sheet / P&L / Cash Flow) by matching keyword
signatures in its own extracted cell content — an earlier approach that
tried to match a table to the nearest heading by *position* on the page
turned out to be unreliable (PyMuPDF's `search_for()` returned identical
bounding boxes for two different headings on the same page of this
document, silently mislabeling every table), so this was replaced with
content-based classification, which is more robust because it doesn't
depend on page layout at all.

**Verified on TVS Motor's real annual report:** Balance Sheet, Profit and
Loss, and Cash Flow tables were all correctly identified and labeled, with
numbers matching the source PDF (e.g. Revenue from operations
₹47,270.32 cr vs. ₹36,251.32 cr prior year, extracted directly from the
table — matching the LLM's independently-retrieved answer to the same
question).

**Honest limitation:** the *Cash Flow Statement* specifically was not
reliably captured in testing — the page-candidate search also matches
smaller borrowings-reconciliation sub-tables that happen to contain
"cash flow" nearby, and those get extracted instead of (or in addition to)
the main statement. Treat the Cash Flow sheet in `financial_tables.xlsx` as
unreliable until manually checked; Balance Sheet and P&L extraction were
materially more reliable in testing. Column-splitting can also be
imprecise on dense multi-column tables — `financial_tables.xlsx` always
includes a README sheet restating these caveats, and every number should
be spot-checked against the source PDF before being used for analysis.

### 2. Red-flag / forensic-accounting scanner

`src/redflags.py` runs a semantic + keyword screen over the report's own
text for six categories: auditor qualifications, going-concern language,
related-party transactions, accounting-policy changes, contingent
liabilities, and debt-covenant language. Every category is always reported
— either the matched passage(s) with page citations, or an explicit "no
flags found" — never silently skipped. Known false-positive patterns (e.g.
every *unqualified* auditor's report contains standard going-concern
*assessment* boilerplate that matches the going-concern keywords but isn't
itself a red flag) are called out inline per category.

### 3. Financial sentiment ensemble

`src/sentiment.py` scores MD&A/outlook passages with an ensemble of
`ProsusAI/finbert` and a ModernBERT-based financial sentiment model
(`AnkitAI/FinSense-ModernBERT-Financial-News-Sentiment-Analysis`), averaging
both models' probabilities — the same ensembling approach as the author's
existing `financial-sentiment-analyzer` project, reused rather than
reinvented.

### 4. Multi-year (YoY) mode

`src/multiyear.py` fetches the last 2-3 annual reports for one company
(`fetch.fetch_annual_reports_multi`) and runs the full analysis on each,
then summarizes how sentiment, red flags, and risk-factor language changed
year over year. It also reads the **latest** filing's own current/prior-year
comparative columns (Indian annual reports already show both years side by
side in every statement) as a free, independent cross-check on top of the
separate-filing comparison.

### 5. Peer / sector comparison mode

`src/peers.py` discovers 2-3 sector peers via screener.in's own
"Peer comparison" table (`fetch.find_peers`) and runs the same
analysis/question across the primary company and its peers side by side.
One peer's fetch/analysis failing doesn't abort the others — it's recorded
as a skipped peer with the error, and the comparison continues.

### 6. One-page research note

`src/research_note.py` assembles key financials (from the extracted
tables), the sentiment read, top risk factors, and the red-flag screen into
one clean note — both as Markdown and as a styled one-page `.xlsx` (colored
section headers, conditional formatting on the sentiment/red-flag cells) —
rather than a dump of raw tool output.

### 7. Hugging Face Spaces UI

`app.py` is a Gradio interface (company/ticker input, mode picker for
single/multi-year/peer, optional question, downloadable research note and
tables) that reuses every module above — nothing is reimplemented for the
UI. See **[DEPLOY_SPACE.md](DEPLOY_SPACE.md)** for how to push it to a free
Hugging Face CPU Space (I don't have Hugging Face credentials in this
environment, so I could not create/deploy the Space myself — the deploy doc
gives the exact 2-minute process). This is in addition to the GitHub Actions
path, which keeps working unchanged for headless/scheduled use.

### Running the Phase 2 features

```bash
# Single report: tables + red flags + sentiment + risk Q&A + research note
python -m src.cli_analyze --mode single --company "TVS Motor Company" \
  --question "What is the EBITDA margin and how did it change YoY?"

# Multi-year (fetches 2 years by default)
python -m src.cli_analyze --mode multiyear --ticker TVSMOTOR --years 2

# Peer comparison (2 peers by default, via screener.in's own grouping)
python -m src.cli_analyze --mode peer --company "TVS Motor Company" --num-peers 2
```

Or trigger the **Full Equity Research Analysis** GitHub Actions workflow
(`.github/workflows/full-analysis.yml`) the same way as the original
workflow, with a `mode` picker (single/multiyear/peer/model).

## Phase 3: financial model + DCF + comps + sensitivity + dashboard

```bash
python -m src.cli_analyze --mode model --company "TVS Motor Company" --num-peers 2
```

Builds one `.xlsx` workbook, `output/financial_model.xlsx`, with 8 tabs:
**Assumptions**, **Income Statement**, **Balance Sheet**, **Cash Flow**,
**DCF**, **Comps**, **Sensitivity**, **Dashboard**. Two historical years
(from the report's own tables, same extraction as Phase 2) plus five
projected years, with every projected cell a real formula — not a pasted
number.

**No AI model of any kind runs to build this.** Historical anchors come
from `src/model_data.py` (regex extraction against the tables Table
Transformer already pulls out) or, for EBITDA, a plain accounting identity
(PBT + Interest + D&A). Everything projected is a live openpyxl formula
referencing the Assumptions tab and/or other statement tabs — it's standard
spreadsheet construction code, the same as Phase 1/2's table extraction
(local, free, no API key, no Claude/Anthropic usage) plus plain arithmetic.
The optional "let red flags inform defaults" idea from the brief is done
the same way: if the company's own extracted EBITDA margin fell YoY, the
default margin assumption is nudged down 2pp with a note — no LLM needed
for that either.

**What's modeled, and the honest simplifications:**
- A self-balancing 3-statement design: PP&E rolls forward on Capex − D&A,
  working-capital lines are driven off DSO/DPO/Inventory-Days assumptions,
  retained earnings rolls forward on PAT − Dividends, and projected cash
  flows from a real Cash Flow Statement back into the Balance Sheet. The
  Balance Sheet carries only the lines that drive this cycle — an "Other
  assets" plug absorbs Investments/Intangibles/etc. not individually
  modeled, so it will **not** tie to the company's full reported Total
  Assets by design (verified algebraically and numerically: the balance
  check holds to 0 for every projected year as long as the historical
  baseline year does, which it's built to).
- Capex and the historical Cash Flow Statement are **not** reliably
  extractable from the source PDF (the same Cash Flow limitation noted in
  Phase 2) — Capex is a flat % of revenue assumption, and historical
  dividends/debt movement are placeholder 0s, clearly flagged in the
  workbook itself.
- Debt is held flat across all projected years (no issuance/repayment
  schedule) — a simplification, not a forecast.
- DCF shows **both** Gordon Growth and Exit Multiple terminal value, side
  by side, per the brief. Comps pulls P/E, ROE, ROCE for the subject and
  its screener.in-discovered peers; **EV/EBITDA comps are not available**
  from screener.in's free ratios panel (a confirmed, documented coverage
  gap, not a bug) — the comps valuation range falls back to P/E only when
  that's the case.
- Sensitivity tabs are live formula grids (WACC × terminal growth, WACC ×
  exit multiple), each cell a from-scratch DCF recompute, with a
  conditional-formatting heatmap.
- Color convention (blue=input, black=same-sheet formula, green=link to
  another sheet, dark red=balance check) follows standard sell-side
  practice. The dashboard's chart types and its "football field" valuation
  chart technique (a stacked horizontal bar: invisible low-value series +
  solid-navy range series) were copied from directly inspecting the user's
  own [anup-engineering-model](https://github.com/Nnd1106/anup-engineering-model)
  workbook, including its #1F4E79 navy. That model does **not** itself use
  a green/red cross-sheet-link color split or a two-tone actual-vs-forecast
  chart color — those two pieces are additions for this round's explicit
  brief, not borrowed style, and are flagged as such in the workbook.

## Known limitations (summary)

- Auto-fetch depends on screener.in's public pages; if that layout changes
  or a company isn't covered, use `--pdf-url`/`--local-file` (single-report
  mode only — multi-year/peer modes always auto-fetch).
- No OCR — scanned/image-only annual reports won't parse.
- The 3B-parameter CPU LLM can answer direct factual questions well but is
  not a substitute for professional judgment on nuanced/synthesis-heavy
  questions. Always check the cited page(s).
- Table extraction is genuinely best-effort: Balance Sheet and P&L were
  reliable in testing, Cash Flow Statement extraction was not (see above) —
  always verify extracted numbers against the source PDF.
- The red-flag scanner is a lightweight keyword+retrieval screen, not a
  substitute for reading the full notes to accounts and auditor's report;
  it can both miss real issues and flag boilerplate as a false positive.
- Multi-year and peer-comparison modes repeat the full (slow) single-report
  analysis 2-3x — expect proportionally longer runs.
- A free Hugging Face CPU Space has no GPU and is often slower than even
  the GitHub Actions free runner in practice; see DEPLOY_SPACE.md.
- The financial model's simplified Balance Sheet will not tie to the
  company's full reported Total Assets (see Phase 3 section above) — by
  design, not a bug. Capex, historical dividends and debt movement are
  placeholders where the source Cash Flow Statement isn't reliably
  extractable. EV/EBITDA comps are unavailable from the free data source
  used. Verify every default assumption before trusting the DCF output.
- This is a research-reading aid, not investment advice.

## Repo layout

```
src/
  fetch.py          # company -> annual report PDF (incl. multi-year, peer discovery)
  parse.py          # PDF -> page-tracked chunks
  embed_index.py    # chunks -> FAISS index (bge-small-en-v1.5)
  retrieve.py       # question -> top-k relevant chunks
  generate.py       # chunks + question -> grounded answer (Qwen2.5-3B GGUF)
  pipeline.py       # original CLI: quick Q&A only (Phase 1)
  tables.py         # PDF -> extracted financial-statement tables (Table Transformer)
  redflags.py       # forensic/red-flag scanner over the report's own text
  sentiment.py      # FinBERT + ModernBERT sentiment ensemble on MD&A/outlook
  analysis.py       # ties tables+redflags+sentiment+RAG together for one report
  multiyear.py      # multi-year (YoY) orchestration
  peers.py          # peer/sector comparison orchestration
  research_note.py  # one-page research note (Markdown + styled .xlsx)
  cli_analyze.py    # CLI for the full feature set (single/multiyear/peer/model)
  model_data.py     # historical financials extraction for the financial model (Phase 3)
  model_styles.py   # shared openpyxl color/formatting conventions (Phase 3)
  financial_model.py # builds the linked 3-statement + DCF + comps + dashboard workbook (Phase 3)
  build_model.py    # orchestration: fetch + extract + ratios + peers -> financial_model.py
app.py              # Gradio UI for Hugging Face Spaces
.github/workflows/research.yml       # Phase 1: quick cited Q&A, workflow_dispatch
.github/workflows/full-analysis.yml  # Phase 2 + 3: full analysis + financial model, workflow_dispatch
DEPLOY_SPACE.md     # how to push app.py to a free Hugging Face Space
```
