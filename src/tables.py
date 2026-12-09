"""Structured financial-statement table extraction.

Uses Microsoft's Table Transformer (TATR) -- two small (28.8M-param) free,
open-weight object-detection models from Hugging Face -- to find table
regions and their row/column grid on each page image. Cell *text* then comes
from the PDF's own text layer (via PyMuPDF word boxes intersected with the
detected grid), not OCR: numbers are exactly what's in the PDF, not a model's
guess at pixels.

Pipeline per candidate page:
  1. Render the page to an image (PyMuPDF).
  2. microsoft/table-transformer-detection -> table bounding box(es).
  3. microsoft/table-transformer-structure-recognition -> row/column bands
     within each detected table.
  4. Map each PDF word (from the text layer) into the row/column cell whose
     band contains its center point.
  5. Assemble a grid -> pandas DataFrame.

Candidate pages are found by text search for statement headers (Balance
Sheet / Statement of Profit and Loss / Cash Flow Statement), not by running
detection on every page -- that keeps this fast enough for a CPU-only CI
runner on a 150-200 page annual report.

Known limitations (see README): works best on simple single-level-header
grids. Multi-row/merged headers, footnote markers glued to numbers, and
multi-page tables that split a statement across two pages are not handled
robustly -- always sanity-check extracted numbers against the source PDF
page cited in the output.
"""
from __future__ import annotations

import gc
import re
import sys
from dataclasses import dataclass
from pathlib import Path

import pymupdf as fitz
import pandas as pd

DETECTION_MODEL = "microsoft/table-transformer-detection"
STRUCTURE_MODEL = "microsoft/table-transformer-structure-recognition"
RENDER_DPI = 200

STATEMENT_HEADERS = {
    "Balance Sheet": [r"balance sheet"],
    "Profit and Loss": [r"statement of profit and loss", r"profit\s*&\s*loss", r"statement of profit & loss"],
    "Cash Flow": [r"cash flow statement", r"statement of cash flow"],
}

CONTENT_SIGNATURES = {
    "Balance Sheet": ["non-current assets", "current assets", "total equity and liabilities", "equity and liabilities"],
    "Profit and Loss": ["revenue from operations", "total income", "profit before tax", "earnings per equity share"],
    "Cash Flow": ["cash flow from operating activities", "cash flow from investing", "cash flow from financing", "net increase in cash"],
}

# PyMuPDF's text layer renders some fonts' "fi"/"fl"/"ff" pairs as a single
# ligature glyph (U+FB00-FB04) instead of the two plain ASCII letters, and
# can separate words that are visually spaced apart in the PDF (e.g. a
# title line laid out with tab stops) with a literal "\t" rather than " ".
# Found via ITC's own filing: its Standalone Statement of Profit and Loss
# heading extracts as "Standalone\tStatement\tof\tProﬁt\tand\tLoss" --
# neither the literal space in STATEMENT_HEADERS' "statement of profit and
# loss" pattern nor plain "profit" in CONTENT_SIGNATURES ever matches that,
# so the heading heuristic silently found nothing on ITC's real P&L page at
# all (not even wrongly -- just nothing), which is what let the Board's-
# Report subsidiary-narrative false positives become this statement type's
# only candidate pages before that was separately excluded. Both artifacts
# are generic PDF-rendering quirks, not specific to one filing, so they are
# normalized away before every text-based match in this module rather than
# patched per-filing.
_LIGATURES = {"ﬀ": "ff", "ﬁ": "fi", "ﬂ": "fl", "ﬃ": "ffi", "ﬄ": "ffl"}


def _normalize_page_text(text: str) -> str:
    for lig, expansion in _LIGATURES.items():
        text = text.replace(lig, expansion)
    # Collapse runs of horizontal whitespace (tabs, repeated spaces) to a
    # single space, but leave newlines alone -- find_statement_headings'
    # line-start anchor (and the auditor's-report exclusion built on it)
    # depends on real "\n" characters surviving this normalization.
    return re.sub(r"[ \t]+", " ", text)


def classify_table_content(df) -> str | None:
    """Classify an extracted table by keyword signatures in its own cell
    text -- more reliable here than page-heading position (see note at the
    call site)."""
    def _norm(v) -> str:
        s = str(v)
        for lig, expansion in _LIGATURES.items():
            s = s.replace(lig, expansion)
        return s.lower()

    blob = " ".join(_norm(v) for v in df.astype(str).values.flatten())
    blob += " " + " ".join(_norm(c) for c in df.columns)
    scores = {stmt: sum(1 for kw in kws if kw in blob) for stmt, kws in CONTENT_SIGNATURES.items()}
    best = max(scores, key=scores.get)
    return best if scores[best] > 0 else None


@dataclass
class ExtractedTable:
    page: int
    statement_type: str  # one of STATEMENT_HEADERS keys, or "Unclassified"
    dataframe: pd.DataFrame


# A real statement heading is immediately followed by "as at" (balance sheet)
# or "for the year ended" (P&L / cash flow) within a short window -- that
# distinguishes the actual table heading from the same phrase appearing deep
# in auditor's-report prose ("...comprise the balance sheet as at...", which
# also happens to be followed by "as at", so we additionally require the
# heading phrase to start at the beginning of a line).
#
# Two real-world layout variations this must tolerate (found via Anup
# Engineering's annual report, which the original version below missed
# entirely -- it labels every statement "Standalone X"/"Consolidated X",
# and its page-top running header ("as at ..." / "for the year ended ...")
# is extracted BEFORE the title line, not after it):
#   1. An optional "Standalone"/"Consolidated" qualifier before the
#      statement name.
#   2. The "as at"/"for the year ended" period phrase landing just before
#      the heading (running header) as well as just after it (immediate
#      sub-title) -- checked via a window on both sides rather than a
#      strict "must follow" regex.
#   3. "Year ended ..." with no "for the" prefix (found via TCS's annual
#      report: its column sub-header reads just "Year ended March 31,
#      2026", not "for the year ended") -- "year ended" is checked instead
#      of "for the year ended", which still matches both phrasings since
#      the longer one contains the shorter one.
#   4. A currency-unit line between the heading and the "Year ended .../As
#      at ..." column sub-header (found via Infosys's annual report:
#      "Standalone Statement of Profit and Loss\n(In ` crore, except
#      equity share and per equity share data)\nParticulars Note Year
#      ended March 31, ..." -- that inserted line pushed "year ended" ~80
#      characters past the heading, outside the original 60-char window,
#      so the real P&L page was silently dropped from the candidate list
#      and only the statement's "(contd.)" continuation page -- which has
#      no PBT/Tax/PAT rows at all -- was scanned instead). Widened to 110
#      chars, comfortably covering that line, without weakening the
#      line-start anchor that is the actual guard against auditor's-report
#      prose.
STATEMENT_QUALIFIER = r"(?:standalone\s+|consolidated\s+)?"
FOLLOWUP_WORDS = ("as at", "year ended")
FOLLOWUP_WINDOW_CHARS = 110

# A sentence like "...which comprise the \nBalance Sheet as at March 31,
# 2026, the Statement of Profit and Loss..." in the auditor's opinion
# paragraph is NOT a real heading, but the PDF's own justified-text line
# wrap can coincidentally put "Balance Sheet" right after a "\n" -- which
# is indistinguishable from a real heading's line-start, and "as at"
# genuinely does follow within the window (found via Infosys's Independent
# Auditor's Report, p.196 of its 2026 filing, which this previously
# misclassified as the Balance Sheet page, starving the real one -- p.208/
# 209 -- of a slot under the per-statement cap). Auditor's-report boiler-
# plate is formulaic enough to exclude by a short, generic phrase list
# rather than by anything specific to one filing.
AUDIT_OPINION_PHRASES = ("we have audited", "report on the audit", "auditor's responsibilit",
                          "basis for opinion", "key audit matter")
# Wider than FOLLOWUP_WINDOW_CHARS on purpose: "We have audited ... which
# comprise the \nBalance Sheet as at ..." puts the trigger phrase itself
# ~120 characters before the false heading match, further back than the
# followup-word window needs to reach for a real heading.
AUDIT_EXCLUDE_WINDOW_CHARS = 250

# A sentence in the MD&A section referring to a statement by name is not
# that statement's own heading either, even though it is immediately
# followed by "year ended ..." and starts at a line of its own -- e.g.
# Infosys's own 2022 filing, p.85: "The function-wise classification of
# the Consolidated Statement of Profit and Loss is as follows: ...
# Particulars Year ended March 31, 2022 % 2021 % / Revenue from
# operations 1,21,641 100.0 1,00,472 100.0 ...". That table is a
# consolidated, percent-of-revenue "common-size" breakdown, not the real
# standalone statement -- but by raw scale its largest cell (the
# consolidated revenue) is bigger than the real statement's, so it won
# the "prefer the larger table" ranking in model_data.extract_financials
# and became the primary source, with every number it fed the model
# wrong by the row's companion percentage. "is as follows" sitting right
# after the statement's name is a reliable, generic tell for "this is a
# sentence citing the statement, not its title" across filings generally.
DESCRIPTIVE_MENTION_PHRASES = ("is as follows", "shown below", "set out below", "given below")


def find_statement_headings(text: str) -> list[tuple[int, str]]:
    """Return [(char_offset, statement_type), ...] for every real statement
    heading found anywhere in the page text, sorted by position -- a single
    PDF page can contain more than one statement (short statements are
    sometimes packed together by the report's layout)."""
    lower = _normalize_page_text(text).lower()
    hits = []
    for stmt_type, patterns in STATEMENT_HEADERS.items():
        for p in patterns:
            for m in re.finditer(r"(?:^|\n)\s*" + STATEMENT_QUALIFIER + p, lower, re.MULTILINE):
                window = lower[max(0, m.start() - FOLLOWUP_WINDOW_CHARS):m.end() + FOLLOWUP_WINDOW_CHARS]
                audit_window = lower[max(0, m.start() - AUDIT_EXCLUDE_WINDOW_CHARS):m.end()]
                if (any(w in window for w in FOLLOWUP_WORDS)
                        and not any(ph in audit_window for ph in AUDIT_OPINION_PHRASES)
                        and not any(ph in window for ph in DESCRIPTIVE_MENTION_PHRASES)):
                    hits.append((m.start(), stmt_type))
    hits.sort(key=lambda h: h[0])
    return hits


CONTENT_SIGNATURE_MIN_HITS = 2

# The Board's Report / MD&A section of an Indian annual report almost
# always opens with its own "Financial performance" / "Financial position"
# highlights table -- genuinely containing statement-level phrases like
# "revenue from operations" or "total assets" (so it clears
# CONTENT_SIGNATURE_MIN_HITS same as the real statement does), but laid out
# as Standalone-vs-Consolidated side by side with a "YoY growth (%)"
# column. model_data.py's extraction has no way to tell a growth-percentage
# column from a genuine rupee value by position alone, so a table shaped
# like this can get a real-looking but wrong figure past it regardless of
# how that extraction logic is written (seen via Infosys's own Board's
# Report, p.34/35 of its 2026 filing,
# which otherwise outranked the real Statement of Profit and Loss / real
# Balance Sheet by raw grand-total scale and became the primary source --
# every revenue/interest number it produced was wrong by hundreds of
# crores). This table shape is itself a reliable, generic tell, common to
# Board's Reports generally and not specific to one filing, so it is
# excluded from the content-signature fallback entirely rather than left
# to lose a ranking contest it can still win by sheer numeric size.
#
# The companion "Financial position" highlights table (same Board's
# Report section, balance-sheet side) has no growth column at all -- just
# both bases' "As at" balances side by side -- so requiring a growth/YoY
# marker as well missed it. Requiring "standalone" and "consolidated" to
# co-occur on the same page is already a narrow, reliable tell on its
# own: a real individual statement page is one or the other, never shown
# paired with its counterpart column-by-column.
def _looks_like_highlights_table(lower_text: str) -> bool:
    return "standalone" in lower_text and "consolidated" in lower_text


# A Board's Report / MD&A section routinely narrates a subsidiary's or
# associate's own results in running prose -- "ITC Infotech India Limited
# recorded revenue from operations of Rs.2288.57 crores (previous year
# Rs.1834.98 crores) and net profit of Rs.517.81 crores..." -- which
# trips CONTENT_SIGNATURES' "revenue from operations"/"profit before
# tax"/"total income" phrases just as reliably as a real P&L table does
# (found via ITC's 2022 filing, p.118/122/124: these subsidiary blurbs
# were picked up as "Profit and Loss" candidate pages and, ranked by
# _grand_total_scale, corrupted Revenue/Equity/Trade-payables for two
# years with a subsidiary's own tiny figures). Unlike the Board's-Report
# "highlights" table (a real, if undesired, TABLE -- excluded above by
# its own distinct shape), this is plain prose with no table on the page
# at all, so no shape-based tell applies; a phrase list naming the
# narrative-disclosure context itself is the only generic guard.
SUBSIDIARY_NARRATIVE_PHRASES = (
    "wholly owned subsidiary", "wholly-owned subsidiary", "a subsidiary of",
    "step-down subsidiary", "joint venture of", "an associate of", "recorded revenue",
)


def _content_signature_hits(text: str, min_hits: int = CONTENT_SIGNATURE_MIN_HITS) -> list[str]:
    """Fallback page-candidate signal, independent of where the statement's
    own title text sits on the page: a page carrying at least `min_hits` of
    a statement type's CONTENT_SIGNATURES keywords is almost certainly that
    statement's real table, whether or not its heading was found nearby (or
    at all) by find_statement_headings.

    Needed because the heading heuristic assumes title-before-data page
    order, which is not universal: Infosys's Standalone Balance Sheet (a
    real filing, not an edge case) prints its title/sub-heading block AFTER
    the asset table it belongs to on that page, so no "Balance Sheet ...
    as at ..." pairing ever appears close together in the extracted text --
    the heading check alone silently drops the page, leaving every Balance
    Sheet line item an unfilled placeholder. Content signatures catch this
    regardless of title position.

    Restricted to Balance Sheet only (never Profit and Loss / Cash Flow):
    the Balance Sheet signature phrases ("non-current assets", "equity and
    liabilities", ...) are formal statement-grid vocabulary that ordinary
    narrative prose essentially never uses, whereas the P&L/Cash-Flow
    signature phrases ("revenue from operations", "profit before tax",
    "total income") are exactly the vocabulary MD&A prose reaches for when
    describing ANY entity's results in a sentence, subsidiaries included
    (see SUBSIDIARY_NARRATIVE_PHRASES above) -- and heading-detection alone
    already finds the real P&L/Cash-Flow pages reliably, so this fallback
    buys nothing there while risking exactly that false-positive class."""
    lower = _normalize_page_text(text).lower()
    if _looks_like_highlights_table(lower) or any(p in lower for p in SUBSIDIARY_NARRATIVE_PHRASES):
        return []
    if sum(1 for kw in CONTENT_SIGNATURES["Balance Sheet"] if kw in lower) >= min_hits:
        return ["Balance Sheet"]
    return []


def find_candidate_pages(pages: list[tuple[int, str]], max_per_statement: int = 3) -> dict[int, list[str]]:
    """Return {page_number: [statement_type, ...]} for pages containing one
    or more real financial-statement headings, capped per statement type
    (standalone + consolidated versions both get included, up to the cap).
    A page can also qualify purely on content signatures (see
    _content_signature_hits) when the heading-position heuristic misses it."""
    found: dict[int, list[str]] = {}
    counts = {k: 0 for k in STATEMENT_HEADERS}
    for page_num, text in pages:
        headings = find_statement_headings(text)
        page_types = []
        for _, stmt_type in headings:
            if counts[stmt_type] >= max_per_statement:
                continue
            page_types.append(stmt_type)
            counts[stmt_type] += 1
        for stmt_type in _content_signature_hits(text):
            if stmt_type in page_types or counts[stmt_type] >= max_per_statement:
                continue
            page_types.append(stmt_type)
            counts[stmt_type] += 1
        if page_types:
            found[page_num] = page_types
    return found


class TableExtractor:
    def __init__(self, det_threshold: float = 0.5, struct_threshold: float = 0.3):
        import torch
        from transformers import AutoImageProcessor, TableTransformerForObjectDetection

        self.torch = torch
        self.det_threshold = det_threshold
        self.struct_threshold = struct_threshold
        print("[tables] loading Table Transformer detection + structure-recognition models...", file=sys.stderr)
        self.det_processor = AutoImageProcessor.from_pretrained(DETECTION_MODEL)
        self.det_model = TableTransformerForObjectDetection.from_pretrained(DETECTION_MODEL).eval()
        self.struct_processor = AutoImageProcessor.from_pretrained(STRUCTURE_MODEL)
        self.struct_model = TableTransformerForObjectDetection.from_pretrained(STRUCTURE_MODEL).eval()
        print("[tables] models loaded.", file=sys.stderr)

    def unload(self):
        del self.det_model, self.struct_model
        gc.collect()

    def _detect(self, processor, model, image, threshold):
        inputs = processor(images=image, return_tensors="pt")
        with self.torch.no_grad():
            outputs = model(**inputs)
        target_sizes = self.torch.tensor([image.size[::-1]])
        results = processor.post_process_object_detection(outputs, threshold=threshold, target_sizes=target_sizes)[0]
        id2label = model.config.id2label
        return [
            {"label": id2label[int(lbl)], "score": float(score), "box": [float(x) for x in box]}
            for score, lbl, box in zip(results["scores"], results["labels"], results["boxes"])
        ]

    def _extract_one_table(self, image, pdf_words, det_box, zoom) -> pd.DataFrame | None:
        from PIL import Image as _  # noqa: F401 (image already a PIL.Image)

        x0, y0, x1, y1 = det_box
        pad = 10
        crop_box = (max(0, x0 - pad), max(0, y0 - pad), min(image.width, x1 + pad), min(image.height, y1 + pad))
        crop = image.crop(crop_box)

        features = self._detect(self.struct_processor, self.struct_model, crop, threshold=self.struct_threshold)
        rows = sorted([f for f in features if f["label"] == "table row"], key=lambda f: f["box"][1])
        cols = sorted([f for f in features if f["label"] == "table column"], key=lambda f: f["box"][0])
        if not rows or not cols:
            return None

        def to_pdf_space(box_in_crop):
            bx0, by0, bx1, by1 = box_in_crop
            return (
                (bx0 + crop_box[0]) / zoom, (by0 + crop_box[1]) / zoom,
                (bx1 + crop_box[0]) / zoom, (by1 + crop_box[1]) / zoom,
            )

        row_boxes = [to_pdf_space(r["box"]) for r in rows]
        col_boxes = [to_pdf_space(c["box"]) for c in cols]

        grid = [["" for _ in col_boxes] for _ in row_boxes]
        for wx0, wy0, wx1, wy1, word, *_ in pdf_words:
            cx, cy = (wx0 + wx1) / 2, (wy0 + wy1) / 2
            row_idx = _find_band(row_boxes, cy, axis="y")
            col_idx = _find_band(col_boxes, cx, axis="x")
            if row_idx is None or col_idx is None:
                continue
            grid[row_idx][col_idx] = (grid[row_idx][col_idx] + " " + word).strip()

        df = pd.DataFrame(grid)
        if len(df) > 1:
            df.columns = df.iloc[0]
            df = df[1:].reset_index(drop=True)
        return df

    def extract_page(self, pdf_path: Path, page_num: int, page_text: str, statement_types: list[str]) -> list[ExtractedTable]:
        """Detect every table on the page and assign each to the statement
        type whose heading sits closest above it in the PDF (by actual text
        position, not just reading order) -- a PDF page sometimes holds more
        than one short statement (e.g. Balance Sheet immediately followed by
        P&L), and the table detector does not always find as many table
        regions as there are headings, so index-order pairing is unreliable."""
        from PIL import Image

        doc = fitz.open(str(pdf_path))
        page = doc[page_num - 1]
        zoom = RENDER_DPI / 72
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        pdf_words = page.get_text("words")  # (x0,y0,x1,y1, word, block, line, word_no)
        doc.close()

        detections = self._detect(self.det_processor, self.det_model, image, threshold=self.det_threshold)
        detections = [t for t in detections if t["label"].lower() == "table"]
        if not detections:
            return []
        detections.sort(key=lambda t: t["box"][1])  # top-to-bottom

        results = []
        fallback_type = statement_types[0] if statement_types else "Unclassified"
        for det in detections:
            df = self._extract_one_table(image, pdf_words, det["box"], zoom)
            if df is None or df.empty:
                continue
            # Classify by the table's own extracted content rather than by
            # heading position on the page: PyMuPDF's search_for() proved
            # unreliable at pinpointing which of two close-together headings
            # (e.g. Balance Sheet immediately followed by P&L on one PDF
            # page) belongs to which detected table, whereas the numbers and
            # row labels actually extracted are an unambiguous signal.
            stmt_type = classify_table_content(df) or fallback_type
            results.append(ExtractedTable(page=page_num, statement_type=stmt_type, dataframe=df))
        return results

    def extract_all(self, pdf_path: Path, pages: list[tuple[int, str]]) -> list[ExtractedTable]:
        candidates = find_candidate_pages(pages)
        page_text_by_num = dict(pages)
        results = []
        for page_num, stmt_types in candidates.items():
            print(f"[tables] scanning p.{page_num} for {', '.join(stmt_types)} table(s)...", file=sys.stderr)
            try:
                tables = self.extract_page(pdf_path, page_num, page_text_by_num.get(page_num, ""), stmt_types)
            except Exception as exc:
                print(f"[tables] failed on p.{page_num}: {exc}", file=sys.stderr)
                tables = []
            results.extend(tables)
        return results


def _find_band(boxes, coord, axis):
    """Return the index of the box whose [start, end] interval on the given
    axis contains `coord`, or the nearest one if none contain it exactly."""
    best_idx, best_dist = None, float("inf")
    for i, box in enumerate(boxes):
        start, end = (box[1], box[3]) if axis == "y" else (box[0], box[2])
        if start <= coord <= end:
            return i
        dist = min(abs(coord - start), abs(coord - end))
        if dist < best_dist:
            best_dist, best_idx = dist, i
    return best_idx if best_dist < 15 else None  # 15pt tolerance for near-misses


TABLE_NOTES = (
    "Extracted with Microsoft Table Transformer (detection + structure-recognition) "
    "reading cell text from the PDF's own text layer, not OCR -- numbers are exact. "
    "Known accuracy limits: column splitting can be imprecise on dense/merged-header "
    "tables, a table can be missed entirely on a page where detection confidence is "
    "low, and on a PDF page that happens to pack two statements very close together "
    "the statement-type label (sheet name) can be misassigned even when the numbers "
    "themselves are extracted correctly. Always check the source page number and "
    "compare a few cells against the PDF before using these numbers in a model."
)


def save_tables_xlsx(tables: list[ExtractedTable], out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        pd.DataFrame({"note": [TABLE_NOTES]}).to_excel(writer, sheet_name="README", index=False)
        if not tables:
            pd.DataFrame({"note": ["No financial-statement tables were detected/extracted in this document."]}).to_excel(writer, sheet_name="Note", index=False)
        used_names = set()
        for t in tables:
            base = t.statement_type[:25]
            name = base
            n = 2
            while name in used_names:
                name = f"{base} ({n})"
                n += 1
            used_names.add(name)
            df = t.dataframe.copy()
            df.insert(0, "source_pdf_page", t.page)
            df.to_excel(writer, sheet_name=name, index=False)
    return out_path
