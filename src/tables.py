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


@dataclass
class ExtractedTable:
    page: int
    statement_type: str  # one of STATEMENT_HEADERS keys, or "Unclassified"
    dataframe: pd.DataFrame


HEADING_WINDOW = 60  # a real statement page has its title as the first heading line;
# the same phrase showing up hundreds of characters into auditor's-report prose
# (e.g. "...comprise the balance sheet as at...") is a false positive.


def find_candidate_pages(pages: list[tuple[int, str]], max_per_statement: int = 3) -> dict[int, str]:
    """Return {page_number: statement_type} for pages whose text *starts with*
    a known financial-statement heading (not just mentions it in prose
    elsewhere on the page), capped per statement type (standalone +
    consolidated versions of the same statement both get included)."""
    found: dict[int, str] = {}
    counts = {k: 0 for k in STATEMENT_HEADERS}
    for page_num, text in pages:
        lower = text.lower()
        head = lower[:HEADING_WINDOW]
        for stmt_type, patterns in STATEMENT_HEADERS.items():
            if counts[stmt_type] >= max_per_statement:
                continue
            if any(re.search(p, head) for p in patterns):
                found[page_num] = stmt_type
                counts[stmt_type] += 1
                break
    return found


class TableExtractor:
    def __init__(self):
        import torch
        from transformers import AutoImageProcessor, TableTransformerForObjectDetection

        self.torch = torch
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

    def extract_page(self, pdf_path: Path, page_num: int, statement_type: str) -> ExtractedTable | None:
        from PIL import Image

        doc = fitz.open(str(pdf_path))
        page = doc[page_num - 1]
        zoom = RENDER_DPI / 72
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)

        tables = self._detect(self.det_processor, self.det_model, image, threshold=0.7)
        tables = [t for t in tables if t["label"].lower() == "table"]
        if not tables:
            doc.close()
            return None
        table = max(tables, key=lambda t: t["score"])
        x0, y0, x1, y1 = table["box"]
        pad = 10
        crop_box = (max(0, x0 - pad), max(0, y0 - pad), min(image.width, x1 + pad), min(image.height, y1 + pad))
        crop = image.crop(crop_box)

        features = self._detect(self.struct_processor, self.struct_model, crop, threshold=0.5)
        rows = sorted([f for f in features if f["label"] == "table row"], key=lambda f: f["box"][1])
        cols = sorted([f for f in features if f["label"] == "table column"], key=lambda f: f["box"][0])
        doc.close()
        if not rows or not cols:
            return None

        def to_pdf_space(box_in_crop):
            bx0, by0, bx1, by1 = box_in_crop
            px0 = (bx0 + crop_box[0]) / zoom
            py0 = (by0 + crop_box[1]) / zoom
            px1 = (bx1 + crop_box[0]) / zoom
            py1 = (by1 + crop_box[1]) / zoom
            return px0, py0, px1, py1

        row_boxes = [to_pdf_space(r["box"]) for r in rows]
        col_boxes = [to_pdf_space(c["box"]) for c in cols]

        doc2 = fitz.open(str(pdf_path))
        words = doc2[page_num - 1].get_text("words")  # (x0,y0,x1,y1, word, block, line, word_no)
        doc2.close()

        grid = [["" for _ in col_boxes] for _ in row_boxes]
        for wx0, wy0, wx1, wy1, word, *_ in words:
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
        return ExtractedTable(page=page_num, statement_type=statement_type, dataframe=df)

    def extract_all(self, pdf_path: Path, pages: list[tuple[int, str]]) -> list[ExtractedTable]:
        candidates = find_candidate_pages(pages)
        results = []
        for page_num, stmt_type in candidates.items():
            print(f"[tables] scanning p.{page_num} for a {stmt_type} table...", file=sys.stderr)
            try:
                table = self.extract_page(pdf_path, page_num, stmt_type)
            except Exception as exc:
                print(f"[tables] failed on p.{page_num}: {exc}", file=sys.stderr)
                table = None
            if table is not None and not table.dataframe.empty:
                results.append(table)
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


def save_tables_xlsx(tables: list[ExtractedTable], out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        if not tables:
            pd.DataFrame({"note": ["No financial-statement tables were detected/extracted. See README limitations."]}).to_excel(writer, sheet_name="Note", index=False)
        used_names = set()
        for t in tables:
            base = t.statement_type[:25]
            name = base
            n = 2
            while name in used_names:
                name = f"{base} ({n})"
                n += 1
            used_names.add(name)
            t.dataframe.to_excel(writer, sheet_name=name, index=False)
    return out_path
