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

# TCS's standalone/consolidated figures are reported as whole crores with
# no decimal point ("11,032"), unlike TVS Motor/Anup Engineering which
# always carry 2 decimals -- an earlier version of this pattern required a
# decimal point, so every row in TCS's real Balance Sheet/P&L tables matched
# zero numbers and the whole model fell back to placeholders.
#
# Matching is deliberately permissive (any bare integer counts, not just
# comma-grouped or decimal ones): TCS also reports some genuine values under
# 1,000 with neither a comma nor a decimal (e.g. "finance costs 16 1,227
# 796" -- 796 is a real prior-year value, not a note reference). The cost of
# that permissiveness is that a row's leading "note" column number (a bare
# small integer right after the label, e.g. the "16" above, or "8" in
# "inventories 8(d) 29 21") also matches -- that's handled in
# _as_current_prior_pair below by dropping a lone leftover number instead
# of here.
#
# Must start with an actual digit, not just "[\d,]+" -- a run of bare
# commas with no digit at all (a cell-boundary/merge artifact seen in real
# extracted rows) matches "[\d,]+" as written, and strip(",") on a
# comma-only token leaves an empty string that float() then rejects.
NUMBER_RE = re.compile(r"\(?-?\d[\d,]*(?:\.\d{1,2})?\)?")

# A line covered by more than one footnote ("Depreciation and amortization
# expenses 2.1, 2.3  2,394  2,619", or "...net 2.17 & 2.21  (285)  (81)",
# or Infosys's own "2.1, 2.2.2 and 2.3" -- a three-way list mixing a
# sub-note ("2.2.2", two dots) with a plain "and" separator) leaves an
# even-but-wrong total count once tokenized -- NUMBER_RE can't tell "2.1"
# or "2.2.2" the note references apart from genuine values by shape
# alone, and the single-leftover-number fix below only drops ONE leading
# number, so extra note references survive and silently get paired or
# summed into the real figures (seen via Infosys's real filing:
# depreciation came out as (4.4, 5,013.0), later (4.3, 5,697.0) -- a sum
# of leftover note-number fragments with real values -- instead of the
# real (2,394, 2,619) / (2,944, 2,753)). ITC's own filing uses a different
# multi-note shape for the same thing -- lettered sub-notes with no dot at
# all ("Revenue From Operations 22A, 22B  81640.11  74238.13"), where
# NUMBER_RE still matches the bare "22" out of each of "22a"/"22b" (it
# stops at the letter), again leaving an even-but-wrong 4-number count
# that the halve-and-sum branch then corrupts (seen as Revenue coming out
# "44"/"46" -- literally 22+22 / 23+23 -- instead of the real value).
# Multi-note references are syntactically distinctive regardless of
# shape -- two or more short note tokens (dotted "N.M"/"N.M.M", or a bare
# number with a single trailing letter like "22a") joined by a comma,
# ampersand or "and", right after the label -- so they are stripped from
# the row text before any number is extracted at all, rather than guessed
# at afterward from the numbers alone.
_NOTE_TOKEN = r"\d{1,2}(?:\.\d{1,2}){1,2}|\d{1,2}[a-z]\b"
MULTI_NOTE_RE = re.compile(rf"\b(?:{_NOTE_TOKEN})(?:\s*(?:,|&|and)\s*(?:{_NOTE_TOKEN}))+\b")


# Some filings' PDF text layer renders "fi"/"fl"/"ff" letter pairs as a
# single ligature glyph (U+FB00-FB04) rather than the two plain ASCII
# letters -- found via ITC's own filing, whose Statement of Changes in
# Equity extracts the row label as "Proﬁt for the year", not "Profit
# for the year". Every metric regex below that contains "profit"
# ("profit for the year", "profit before tax", ...) silently matches zero
# rows on a filing like this unless the ligature is expanded back to
# plain letters first -- a generic PDF-rendering quirk, not specific to
# one filing (see the matching fix in tables.py for the same root cause
# at the page-heading level).
_LIGATURES = {"ﬀ": "ff", "ﬁ": "fi", "ﬂ": "fl", "ﬃ": "ffi", "ﬄ": "ffl"}


def _normalize(text: str) -> str:
    text = str(text)
    for lig, expansion in _LIGATURES.items():
        text = text.replace(lig, expansion)
    return re.sub(r"\s+", " ", text).strip().lower()


def _row_text(row) -> str:
    return _normalize(" ".join(str(v) for v in row.values if v is not None and str(v) != "nan"))


def _tokens_in(text: str) -> list[str]:
    text = MULTI_NOTE_RE.sub(" ", text)
    return NUMBER_RE.findall(text)


def _token_value(tok: str) -> float:
    neg = tok.startswith("(") and tok.endswith(")")
    val = float(tok.strip("()").replace(",", ""))
    return -val if neg else val


def _numbers_in(text: str) -> list[float]:
    return [_token_value(tok) for tok in _tokens_in(text)]


@dataclass
class MetricRule:
    key: str
    patterns: list[str]            # regex patterns tried in order; first hit wins
    exclude: list[str] | None = None  # if any of these substrings present, skip the row
    sum_matches: bool = False       # sum every matching row instead of taking the first


PNL_RULES = [
    MetricRule("revenue", [r"revenue from operations"]),
    MetricRule("total_income", [r"total income"]),
    MetricRule("employee_expense", [r"employee benefits? expenses?"]),
    # Singular "Finance cost" (Infosys's own wording) vs. plural "Finance
    # costs" (TVS Motor/Anup) -- both real, both mean the same line.
    MetricRule("finance_costs", [r"finance costs?"]),
    # Both US and UK spellings appear across real filings (Infosys:
    # "amortization expenses" with a z and a trailing s; TVS Motor/Anup:
    # "amortisation expense", British spelling, no trailing s).
    MetricRule("depreciation", [r"depreciation and amorti[sz]ation expenses?"]),
    MetricRule("pbt", [r"profit before tax from continuing operations", r"profit before tax\b"],
               exclude=["exceptional items"]),
    MetricRule("tax_expense", [r"total tax expense.*continuing", r"total tax expense"]),
    # Infosys's own P&L never sums its two tax lines into one "Total tax
    # expense" row -- it just lists "Current tax" then "Deferred tax" and
    # jumps straight to "Profit for the year". Kept as separate rules
    # (summed as a fallback in extract_financials, only when no direct
    # tax_expense total was found) rather than folded into tax_expense's
    # own patterns, so a company that DOES report a total is never
    # double-counted against its own current/deferred sub-lines.
    # exclude guards against a table-structure-recognition artifact seen via
    # Infosys's real filing: "Deferred tax" and "Profit for the year" are
    # two separate, single-line rows in the source PDF that landed in one
    # detected row band ("deferred tax profit for the year 2.17 (913)
    # 29,211 (963) 25,568") -- the numbers from the two different lines
    # interleave column-by-column rather than group by line, which no
    # generic pairing rule can safely untangle, so this row must be
    # skipped for BOTH rules rather than guessed at (it otherwise paired
    # a note's deferred-tax figure with PAT and summed them into a wrong,
    # but plausible-looking, number for both).
    MetricRule("current_tax", [r"\bcurrent tax\b"], exclude=["profit for the year"]),
    MetricRule("deferred_tax", [r"\bdeferred tax\b"], exclude=["profit for the year"]),
    MetricRule("pat", [r"profit for the year attributable to owners",
                        r"profit / \(loss\) for the year \(",
                        r"profit for the year \(",
                        # Broad fallback for reports (e.g. TCS) whose total-
                        # PAT row is plain "Profit for the year 49,454
                        # 48,797" -- no parenthetical formula reference, no
                        # "attributable to owners" suffix. Must require a
                        # number (or parenthetical formula ref, then a
                        # number) directly after "year", with nothing else
                        # in between: some reports (e.g. TVS Motor) also
                        # have "Profit for the year from continuing
                        # operations (...)" and "...from discontinued
                        # operations (...)" sub-total rows nearby, and a
                        # looser pattern here previously matched the
                        # continuing-operations sub-total instead of the
                        # true total.
                        r"profit for the year(?:\s*\([^)]*\))?\s+[\d\-]"],
               exclude=["deferred tax", "current tax"]),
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
    MetricRule("trade_payables_outstanding", [r"outstanding dues", r"^trade payables\b"], sum_matches=True),
]


def _is_note_shaped(tok: str) -> bool:
    """Whether `tok` (a raw NUMBER_RE match, before float conversion) has
    the surface FORM of a footnote/cross-reference number rather than a
    genuine financial figure -- a company-agnostic, format-based test,
    not a guess tuned to any one filing's numbers.

    Indian annual reports format a genuine value one of two ways: with
    comma thousands-grouping once it reaches four digits ("1,29,021.35"),
    or, for a smaller figure, with no comma but exactly two decimal
    digits ("83,855.00"'s own fractional part, or a sub-1,000 whole-crore
    value some filings still write as "x.00"). A footnote reference never
    does either -- it has no comma (a note number is never in the
    thousands) and at most one digit after an optional decimal point:
    a bare integer ("26", "355") or a dotted sub-note that survived
    MULTI_NOTE_RE as a single token ("2.1"). Those two surface
    properties -- comma presence, decimal-digit count -- are true of
    every Indian filing's own number formatting, not just the ones this
    project has happened to test against.

    This test is deliberately never applied to the row's own final two
    numbers (see _as_current_prior_pair) -- a genuine sub-1,000,
    no-decimal value (TCS's own convention: "finance costs 16 1,227
    796", where 796 is a real prior-year figure) has this exact note-like
    surface form too, so using it to judge the final pair itself would
    reject real data. It is only safe, and only needed, as a check on
    whatever sits BEFORE that pair."""
    body = tok.strip("()")
    if "," in body:
        return False
    if "." in body:
        return len(body.split(".", 1)[1]) == 1
    return True


def _as_current_prior_pair(tokens: list[str]) -> tuple[float, float] | None:
    """A matched row's "Note" column(s) sit between the label and the real
    current/prior values, and can carry more than one bare reference
    number -- a single digit, a dotted or lettered sub-note (stripped
    earlier by MULTI_NOTE_RE), or, found via Tata Steel's own filing, two
    bare numbers with no punctuation between them at all ("revenue from
    operations 26 355 1,29,021.35 84,132.92"). Whatever precedes the
    real pair, in every case found by testing this project against real
    filings (Infosys, ITC, Tata Steel, Tata Motors), the real (current,
    prior) values are the LAST two numbers in the row.

    Rather than assume that and take the last two unconditionally (which
    is exactly how this function used to work, and which breaks the
    moment a row doesn't fit the assumption -- found via Tata Motors'
    own filing, where Table Transformer merged three adjacent sub-items
    into one detected row, "total revenue from operations 82,611 278 (0)
    82,889 968 (2) 83,855": the last two numbers there are "(2)", a
    rounding-adjustment marker misread as -2 same as any parenthesized
    figure, and 83,855 -- the real current-year total, 82,889, sits
    third from the end and never makes it into the pair at all), this
    now VERIFIES the assumption before trusting it: every number before
    the final two must itself look like a note reference by its own
    surface form (see _is_note_shaped) -- if even one of them looks like
    a genuine value instead (has a comma, or two decimal digits), the row
    doesn't cleanly reduce to "notes, then the real pair", and no
    position-based rule can safely say which numbers are real. That is a
    structural check on the row's own formatting, not a pattern matched
    to one company's numbers -- it generalizes to any filing with this
    shape, not just the one that first revealed it, and it would have
    caught the Tata Motors row above (82,611 and 82,889 both carry a
    comma) without needing to know anything about Tata Motors at all.

    One more check, kept from before and still needed even once the row
    passes the one above: a dropped-current-year-column case, where
    extraction leaves only a note reference and the real prior-year
    value ("revenue from operations (2) 83,855.00" -> exactly two
    numbers, both "pass" the check above trivially since there's nothing
    before them to verify). A genuine one-year collapse to a number
    under 100 while the matching figure is tens of thousands essentially
    never happens for a real line item, so when the final pair itself has
    one side note-reference-sized and the other 50x+ larger, that is
    still reported as missing rather than fabricated."""
    if len(tokens) < 2:
        return None
    leading, (cur_tok, prior_tok) = tokens[:-2], tokens[-2:]
    if not all(_is_note_shaped(t) for t in leading):
        return None
    cur, prior = _token_value(cur_tok), _token_value(prior_tok)
    small, large = sorted((abs(cur), abs(prior)))
    if small < 100 and large > 0 and small * 50 < large:
        return None
    return cur, prior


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
            pair = _as_current_prior_pair(_tokens_in(text))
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
    if pnl.get("tax_expense") is None and pnl.get("current_tax") is not None and pnl.get("deferred_tax") is not None:
        cur_yr_current, prior_yr_current = pnl["current_tax"]
        cur_yr_deferred, prior_yr_deferred = pnl["deferred_tax"]
        pnl["tax_expense"] = (cur_yr_current + cur_yr_deferred, prior_yr_current + prior_yr_deferred)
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
