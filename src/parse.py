"""Extract text from an annual report PDF and split it into retrievable chunks."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from pypdf import PdfReader

CHUNK_SIZE_CHARS = 3000  # ~750 tokens
CHUNK_OVERLAP_CHARS = 400


@dataclass
class Chunk:
    chunk_id: int
    text: str
    page_start: int  # 1-indexed
    page_end: int


def extract_pages(pdf_path: Path) -> list[tuple[int, str]]:
    """Return [(page_number_1_indexed, text), ...], skipping unreadable pages."""
    reader = PdfReader(str(pdf_path))
    pages = []
    for i, page in enumerate(reader.pages, start=1):
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""
        text = text.strip()
        if text:
            pages.append((i, text))
    if not pages:
        raise ValueError(
            f"No extractable text found in {pdf_path}. It may be a scanned "
            "image-only PDF, which this pipeline does not OCR."
        )
    return pages


def chunk_pages(
    pages: list[tuple[int, str]],
    chunk_size: int = CHUNK_SIZE_CHARS,
    overlap: int = CHUNK_OVERLAP_CHARS,
) -> list[Chunk]:
    """Concatenate page text with page markers, then split into overlapping chunks
    while tracking which page(s) each chunk came from, for citation."""
    # Build one long string with inline page markers so we can recover page
    # numbers after windowing across page boundaries.
    full_text = ""
    marker_positions: list[tuple[int, int]] = []  # (char_offset, page_number)
    for page_num, text in pages:
        marker_positions.append((len(full_text), page_num))
        full_text += text + "\n\n"

    chunks: list[Chunk] = []
    start = 0
    chunk_id = 0
    n = len(full_text)
    while start < n:
        end = min(start + chunk_size, n)
        piece = full_text[start:end].strip()
        if piece:
            page_start = _page_at_offset(marker_positions, start)
            page_end = _page_at_offset(marker_positions, end - 1)
            chunks.append(Chunk(chunk_id=chunk_id, text=piece, page_start=page_start, page_end=page_end))
            chunk_id += 1
        if end == n:
            break
        start = end - overlap
    return chunks


def _page_at_offset(marker_positions: list[tuple[int, int]], offset: int) -> int:
    page = marker_positions[0][1]
    for pos, pg in marker_positions:
        if pos <= offset:
            page = pg
        else:
            break
    return page


def parse_pdf_to_chunks(pdf_path: Path) -> list[Chunk]:
    pages = extract_pages(pdf_path)
    return chunk_pages(pages)
