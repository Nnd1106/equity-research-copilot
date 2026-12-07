"""Similarity search over a built FAISS index."""
from __future__ import annotations

from dataclasses import dataclass

import faiss

from .embed_index import embed_texts
from .parse import Chunk


@dataclass
class RetrievedChunk:
    chunk: Chunk
    score: float


def retrieve(query: str, index: faiss.Index, chunks: list[Chunk], top_k: int = 5) -> list[RetrievedChunk]:
    query_vec = embed_texts([query], is_query=True)
    scores, indices = index.search(query_vec, top_k)
    results = []
    for score, idx in zip(scores[0], indices[0]):
        if idx == -1:
            continue
        results.append(RetrievedChunk(chunk=chunks[idx], score=float(score)))
    return results
