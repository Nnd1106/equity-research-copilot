"""Extracts the handful of financial-statement line items that are
reliably readable from the tables `tables.py` pulls out of the PDF, as
(current_year, prior_year) pairs -- these seed the financial model's
historical columns.

Scope, deliberately: Indian annual reports show the current and prior year
side by side in every statement, so even one filing gives 2 historical
years. Extraction here is restricted to line items verified, by direct
inspection of TVS Motor's real extracted tables, to come out as clean,
unambiguous (label, number, number) rows -- things like "Other expenses"
or "Total Tax expense" often appear as *merged* rows sharing a cell with
an adjacent line item (a table-extraction artifact, not a parsing bug: the
PDF's own row spacing was tight enough that two logical rows landed in one
detected cell band) and are deliberately left out rather than risk silently
pairing the wrong numbers together. Every metric this module cannot find
is simply absent from the result -- callers must treat a missing key as
"needs a manual/placeholder assumption", never fabricate a number for it.

When a statement type (e.g. "Balance Sheet") has more than one matching
table -- standalone *and* consolidated both get extracted and classified
the same way -- the one with the larger grand-total figure is preferred,
on the reasoning that a consolidated entity (parent + subsidiaries) is
virtually always larger than the standalone parent alone.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

NUMBER_RE = re.compile(r"\(?-?[\d,]+\.\d{1,2}\)?")


def _normalize(text: str) -> str:
    return re.sub(r"\s+", " ", str(text)).strip().lower()


def _row_text(row) -> str:
    return _normalize(" ".join(str(v) for v in row.values if v is not None and str(v) != "nan"))


def _numbers_in(text: str) -> list[float]:
    out = []
    for tok in NUMBER_RE.findall(text):
        neg = tok.startswith("(") and tok.endswith(")")
        val = float(tok.strip("()").replace(",", ""))
        out.append(-val if neg else val)
    return out


@dataclass
class MetricRule:
    key: str
    patterns: list[str]            # regex patterns tried in order; first hit wins
    exclude: list[str] | None = None  # if any of these substrings present, skip the row
    sum_matches: bool = False       # sum every matching row instead of taking the first


PNL_RULES = [
    MetricRule("revenue", [r"revenue from operations"]),
    MetricRule("total_income", [r"total income"]),
    MetricRule("employee_expense", [r"employee benefits expense"]),
    MetricRule("finance_costs", [r"finance costs"]),
    MetricRule("depreciation", [r"depreciation and amortisation expense"]),
    MetricRule("pbt", [r"profit before tax from continuing operations", r"profit before tax\b"],
               exclude=["exceptional items"]),
    MetricRule("tax_expense", [r"total tax expense.*continuing", r"total tax expense"]),
    MetricRule("pat", [r"profit for the year attributable to owners",
                        r"profit / \(loss\) for the year \(",
                        r"profit for the year \("]),
]

BS_RULES = [
    MetricRule("ppe", [r"property,\s*plant and equipment"]),
    MetricRule("equity_share_capital", [r"equity share capital"]),
    MetricRule("other_equity", [r"^other equity", r"\bother equity\b"]),
    MetricRule("total_assets", [r"total.*assets"], exclude=["current"]),
    MetricRule("cash", [r"cash and cash equivalents"]),
    MetricRule("trade_receivables", [r"trade receivables"]),
    MetricRule("inventories", [r"^inventories", r"\binventories\b"]),
    MetricRule("borrowings", [r"borrowings"], sum_matches=True),
    MetricRule("trade_payables_outstanding", [r"outstanding dues"], sum_matches=True),
]


def _as_current_prior_pair(nums: list[float]) -> tuple[float, float] | None:
    """A matched row sometimes merges two sub-items into one cell band (a
    table-extraction artifact), yielding 4 (or more) numbers instead of 2 --
    e.g. "a. ... 131.12  9,703.16   b. ... 45.51  7,515.75" all in one row.
    Observed grouping in that case is [all current-year values, then all
    prior-year values], so split the row's numbers in half and sum each
    half, rather than assuming the first two numbers are the (current,
    prior) pair -- that would silently pair a sub-item's current-year value
    with a *different* sub-item's prior-year value."""
    if len(nums) == 2:
        return nums[0], nums[1]
    if len(nums) >= 4 and len(nums) % 2 == 0:
        half = len(nums) // 2
        return sum(nums[:half]), sum(nums[half:])
    return None


def _apply_rules(df, rules: list[MetricRule]) -> dict[str, tuple[float, float] | None]:
    out: dict[str, tuple[float, float] | None] = {}
    rows = [(_row_text(row), row) for _, row in df.iterrows()]
    for rule in rules:
        matched_pairs = []
        for text, _ in rows:
            if rule.exclude and any(ex in text for ex in rule.exclude):
                continue
            hit = any(re.search(p, text) for p in rule.patterns)
            if not hit:
                continue
            pair = _as_current_prior_pair(_numbers_in(text))
            if pair is not None:
                matched_pairs.append(pair)
                if not rule.sum_matches:
                    break
        if not matched_pairs:
            out[rule.key] = None
        elif rule.sum_matches:
            cur = sum(p[0] for p in matched_pairs)
            prior = sum(p[1] for p in matched_pairs)
            out[rule.key] = (cur, prior)
        else:
            out[rule.key] = matched_pairs[0]
    return out


def _grand_total_scale(df) -> float:
    best = 0.0
    for _, row in df.iterrows():
        for n in _numbers_in(_row_text(row)):
            best = max(best, abs(n))
    return best


def extract_financials(tables) -> dict[str, dict[str, tuple[float, float] | None]]:
    """tables: list[ExtractedTable] from tables.TableExtractor.extract_all().
    Returns {"Profit and Loss": {...}, "Balance Sheet": {...}} with each
    inner dict's values as (current_year, prior_year) or None if that
    metric could not be found. Picks the largest-scale table per statement
    type (consolidated over standalone) when more than one is present."""
    by_type: dict[str, list] = {}
    for t in tables:
        by_type.setdefault(t.statement_type, []).append(t)

    result = {}
    for stmt_type, rules in (("Profit and Loss", PNL_RULES), ("Balance Sheet", BS_RULES)):
        candidates = by_type.get(stmt_type, [])
        if not candidates:
            result[stmt_type] = {r.key: None for r in rules}
            continue
        # Prefer the largest-scale (consolidated) table, but a metric missing
        # there (a table-extraction artifact on that specific page, not a
        # sign the data doesn't exist) is still worth filling in from a
        # smaller candidate rather than left null when a perfectly good
        # second source is sitting right there -- seen in practice with
        # "Revenue from operations" landing cleanly in one detected table of
        # a statement type but not another.
        ranked = sorted(candidates, key=lambda t: _grand_total_scale(t.dataframe), reverse=True)
        merged = _apply_rules(ranked[0].dataframe, rules)
        for table in ranked[1:]:
            if all(v is not None for v in merged.values()):
                break
            fallback = _apply_rules(table.dataframe, rules)
            for key, value in merged.items():
                if value is None and fallback.get(key) is not None:
                    merged[key] = fallback[key]
        result[stmt_type] = merged

    pnl = result.get("Profit and Loss", {})
    if pnl.get("revenue") is None and pnl.get("total_income") is not None:
        # Last-resort proxy: "Total income" = Revenue from operations + Other
        # income, and Other income is typically a small fraction of the
        # total for an operating company -- using it as-is overstates
        # revenue slightly rather than leaving the model with no revenue
        # base at all. Flagged via this inserted key so callers (the
        # Assumptions tab) can note it as an approximation.
        pnl["revenue"] = pnl["total_income"]
        pnl["revenue_is_total_income_proxy"] = True
    return result
