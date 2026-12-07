"""Financial sentiment scoring for MD&A / outlook narrative sections.

Ensemble of two free, open-weight Hugging Face models, same approach as the
standalone financial-sentiment-analyzer project this reuses:
  1. ProsusAI/finbert                                             - classic financial BERT
  2. AnkitAI/FinSense-ModernBERT-Financial-News-Sentiment-Analysis - newer ModernBERT backbone

Both run 100% locally/offline after the first download; no API key, no cost.
Scores are simple-averaged across the two models' probability distributions,
which is more robust than trusting either model alone.
"""
from __future__ import annotations

import gc
import re
import sys
from dataclasses import dataclass

MODEL_A = "ProsusAI/finbert"
MODEL_B = "AnkitAI/FinSense-ModernBERT-Financial-News-Sentiment-Analysis"

LABEL_MAP = {
    "positive": "Positive", "pos": "Positive", "label_0": "Positive",
    "negative": "Negative", "neg": "Negative", "label_1": "Negative",
    "neutral": "Neutral", "label_2": "Neutral",
}

MDA_SEARCH_TERMS = (
    "management discussion and analysis",
    "business overview and outlook",
    "outlook for fy",
    "cautionary statement",
)


@dataclass
class SentimentResult:
    text: str
    label: str
    score: float
    net_score: float
    model_a_label: str
    model_b_label: str
    page_start: int | None = None
    page_end: int | None = None


class EnsembleFinancialSentiment:
    def __init__(self, device: str | None = None):
        import torch
        from transformers import AutoModelForSequenceClassification, AutoTokenizer

        self.torch = torch
        self.device = device or ("cuda" if torch.cuda.is_available() else "cpu")
        print(f"[sentiment] loading FinBERT + FinSense-ModernBERT onto {self.device} "
              "(first run downloads ~800MB, cached after)...", file=sys.stderr)

        self.tok_a = AutoTokenizer.from_pretrained(MODEL_A)
        self.model_a = AutoModelForSequenceClassification.from_pretrained(MODEL_A).to(self.device).eval()
        self.tok_b = AutoTokenizer.from_pretrained(MODEL_B)
        self.model_b = AutoModelForSequenceClassification.from_pretrained(MODEL_B).to(self.device).eval()
        print("[sentiment] models loaded.", file=sys.stderr)

    @staticmethod
    def _normalize_label(raw_label: str) -> str:
        key = raw_label.strip().lower()
        return LABEL_MAP.get(key, raw_label.strip().capitalize())

    def _score_one(self, tok, model, text: str):
        inputs = tok(text, return_tensors="pt", truncation=True, max_length=256).to(self.device)
        with self.torch.no_grad():
            logits = model(**inputs).logits
        probs = self.torch.softmax(logits, dim=-1)[0].cpu().tolist()
        id2label = model.config.id2label
        labeled = {self._normalize_label(id2label[i]): p for i, p in enumerate(probs)}
        for k in ("Positive", "Negative", "Neutral"):
            labeled.setdefault(k, 0.0)
        return labeled

    def analyze(self, text: str, page_start: int | None = None, page_end: int | None = None) -> SentimentResult:
        text = text.strip()
        if not text:
            return SentimentResult(text, "Neutral", 0.0, 0.0, "Neutral", "Neutral", page_start, page_end)

        probs_a = self._score_one(self.tok_a, self.model_a, text)
        probs_b = self._score_one(self.tok_b, self.model_b, text)
        ensembled = {k: (probs_a[k] + probs_b[k]) / 2 for k in ("Positive", "Negative", "Neutral")}
        winner = max(ensembled, key=ensembled.get)
        net_score = ensembled["Positive"] - ensembled["Negative"]
        label_a = max(probs_a, key=probs_a.get)
        label_b = max(probs_b, key=probs_b.get)

        return SentimentResult(
            text=text, label=winner, score=ensembled[winner], net_score=net_score,
            model_a_label=label_a, model_b_label=label_b,
            page_start=page_start, page_end=page_end,
        )

    def analyze_many(self, chunks) -> list[SentimentResult]:
        return [self.analyze(c.text, c.page_start, c.page_end) for c in chunks]

    def unload(self):
        del self.model_a, self.model_b
        gc.collect()


def find_mda_chunks(chunks, max_chunks: int = 6):
    """Pick the chunks most likely to be MD&A / outlook narrative, by simple
    keyword matching on known section headers (cheap, no extra model call)."""
    hits = []
    for c in chunks:
        lower = c.text.lower()
        if any(term in lower for term in MDA_SEARCH_TERMS):
            hits.append(c)
    return hits[:max_chunks] if hits else []


def split_into_sentences(text: str) -> list[str]:
    text = re.sub(r"\s+", " ", text).strip()
    parts = re.split(r"(?<=[.!?])\s+(?=[A-Z0-9])", text)
    return [p.strip() for p in parts if len(p.strip()) > 15]


def summarize_results(results: list[SentimentResult]) -> dict:
    n = len(results)
    if n == 0:
        return {"n": 0, "overall_tone": "N/A (no MD&A/outlook text located)"}
    pos = sum(1 for r in results if r.label == "Positive")
    neg = sum(1 for r in results if r.label == "Negative")
    neu = sum(1 for r in results if r.label == "Neutral")
    avg_net = sum(r.net_score for r in results) / n
    tone = "Positive" if avg_net > 0.1 else "Negative" if avg_net < -0.1 else "Mixed / Neutral"
    return {"n": n, "positive": pos, "negative": neg, "neutral": neu, "avg_net_score": round(avg_net, 4), "overall_tone": tone}
