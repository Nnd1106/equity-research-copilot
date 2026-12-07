"""Forensic-accounting red-flag scanner.

For each category, runs a semantic search against the already-built FAISS
index (no new model needed -- reuses the bge-small-en-v1.5 embedder) and
keeps only the retrieved passages that also contain a category-specific
keyword, which filters out semantically-similar-but-irrelevant text. Every
category is always reported: either the matched passage(s) with their page
number, or an explicit "no flags found for this category" -- never silently
skipped.

This is a lightweight *screen*, not a formal audit opinion. It is meant to
point a human analyst at passages worth reading closely, not to replace
reading the report.
"""
from __future__ import annotations

from dataclasses import dataclass

from .retrieve import retrieve

CATEGORIES = {
    "auditor_qualification": {
        "label": "Auditor qualification / adverse or disclaimer of opinion",
        "query": "qualified opinion disclaimer of opinion adverse opinion basis for qualified opinion auditor",
        "keywords": ["qualified opinion", "disclaimer of opinion", "adverse opinion", "basis for qualified", "except for the effects"],
    },
    "going_concern": {
        "label": "Going-concern / material uncertainty language",
        "query": "material uncertainty related to going concern ability to continue as a going concern",
        "keywords": ["going concern", "material uncertainty"],
    },
    "related_party": {
        "label": "Related-party transactions",
        "query": "related party transactions disclosures key management personnel compensation",
        "keywords": ["related part"],
    },
    "accounting_policy_change": {
        "label": "Accounting-policy changes / restatement",
        "query": "change in accounting policy change in accounting estimate restated prior period comparatives",
        "keywords": ["change in accounting policy", "change in accounting estimate", "restated", "prior period error"],
    },
    "contingent_liabilities": {
        "label": "Contingent liabilities / claims not acknowledged as debt",
        "query": "contingent liabilities claims not acknowledged as debt litigation pending tax demands",
        "keywords": ["contingent liabilit", "claims not acknowledged"],
    },
    "debt_covenants": {
        "label": "Debt covenants / default language",
        "query": "financial covenants loan agreement breach of covenant default in repayment of borrowings",
        "keywords": ["covenant", "default in repayment", "breach of"],
    },
}


@dataclass
class RedFlagHit:
    category: str
    label: str
    page_start: int
    page_end: int
    score: float
    excerpt: str
    matched_keyword: str


def scan_red_flags(index, chunks, top_k: int = 6, score_threshold: float = 0.45) -> dict[str, list[RedFlagHit]]:
    """Returns {category_key: [RedFlagHit, ...]} -- an empty list means the
    category was checked and nothing matched (still present in the dict)."""
    results: dict[str, list[RedFlagHit]] = {}
    for key, cfg in CATEGORIES.items():
        hits = []
        retrieved = retrieve(cfg["query"], index, chunks, top_k=top_k)
        for r in retrieved:
            if r.score < score_threshold:
                continue
            lower = r.chunk.text.lower()
            matched = next((kw for kw in cfg["keywords"] if kw in lower), None)
            if matched:
                hits.append(
                    RedFlagHit(
                        category=key,
                        label=cfg["label"],
                        page_start=r.chunk.page_start,
                        page_end=r.chunk.page_end,
                        score=r.score,
                        excerpt=r.chunk.text[:600],
                        matched_keyword=matched,
                    )
                )
        results[key] = hits
    return results


CATEGORY_CAVEATS = {
    "going_concern": (
        "Every unqualified auditor's report contains standard boilerplate "
        "about *how* going-concern is assessed (\"if a material uncertainty "
        "exists, we would...\"). That boilerplate matches this category's "
        "keywords but is NOT itself a red flag. Read each excerpt for whether "
        "it is this standard conditional language, or an affirmative "
        "statement that a material uncertainty *does* exist -- only the "
        "latter is actually concerning."
    ),
    "debt_covenants": (
        "The word \"covenant\" also appears in unrelated legal/ESOP "
        "boilerplate (e.g. trust deeds), which this keyword match cannot "
        "distinguish from an actual loan-covenant breach. Verify context."
    ),
}


def format_red_flags_markdown(results: dict[str, list]) -> str:
    lines = [
        "## Forensic / red-flag scan",
        "",
        "_This is a lightweight keyword+semantic-retrieval screen meant to "
        "point a human analyst at passages worth reading closely -- it is "
        "not a substitute for reading the full notes to accounts and "
        "auditor's report, and can both miss real issues and flag boilerplate "
        "as a false positive (see per-category notes below)._",
        "",
    ]
    any_flag = False
    for key, cfg in CATEGORIES.items():
        hits = results.get(key, [])
        lines.append(f"### {cfg['label']}")
        if key in CATEGORY_CAVEATS:
            lines.append(f"> ⚠ {CATEGORY_CAVEATS[key]}")
        if not hits:
            lines.append("No major flags found for this category.")
        else:
            any_flag = True
            for h in hits:
                page_label = f"p. {h.page_start}" if h.page_start == h.page_end else f"pp. {h.page_start}-{h.page_end}"
                lines.append(f"- **{page_label}** (matched \"{h.matched_keyword}\", similarity {h.score:.2f}): {h.excerpt[:300].strip()}...")
        lines.append("")
    if not any_flag:
        lines.append("_No category triggered any match in this report._")
    return "\n".join(lines)
