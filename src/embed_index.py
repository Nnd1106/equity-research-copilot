"""Embed chunks with a small sentence-transformers model and index them in FAISS."""
from __future__ import annotations

import json
import pickle
from pathlib import Path

import faiss
import numpy as np
from sentence_transformers import SentenceTransformer

from .parse import Chunk

EMBED_MODEL_NAME = "BAAI/bge-small-en-v1.5"  # ~130MB, free, Apache-2.0
QUERY_INSTRUCTION = "Represent this sentence for searching relevant passages: "

_embedder: SentenceTransformer | None = None


def get_embedder() -> SentenceTransformer:
    global _embedder
    if _embedder is None:
        _embedder = SentenceTransformer(EMBED_MODEL_NAME)
    return _embedder


def embed_texts(texts: list[str], is_query: bool = False) -> np.ndarray:
    embedder = get_embedder()
    if is_query:
        texts = [QUERY_INSTRUCTION + t for t in texts]
    vectors = embedder.encode(texts, normalize_embeddings=True, show_progress_bar=False)
    return np.asarray(vectors, dtype="float32")


def build_index(chunks: list[Chunk]) -> faiss.Index:
    vectors = embed_texts([c.text for c in chunks], is_query=False)
    dim = vectors.shape[1]
    index = faiss.IndexFlatIP(dim)  # cosine similarity via normalized inner product
    index.add(vectors)
    return index


def save_index(index: faiss.Index, chunks: list[Chunk], index_dir: Path) -> None:
    index_dir.mkdir(parents=True, exist_ok=True)
    faiss.write_index(index, str(index_dir / "faiss.index"))
    with open(index_dir / "chunks.pkl", "wb") as f:
        pickle.dump(chunks, f)
    with open(index_dir / "meta.json", "w") as f:
        json.dump({"embed_model": EMBED_MODEL_NAME, "num_chunks": len(chunks)}, f)


def load_index(index_dir: Path) -> tuple[faiss.Index, list[Chunk]]:
    index = faiss.read_index(str(index_dir / "faiss.index"))
    with open(index_dir / "chunks.pkl", "rb") as f:
        chunks = pickle.load(f)
    return index, chunks


def index_exists(index_dir: Path) -> bool:
    return (index_dir / "faiss.index").exists() and (index_dir / "chunks.pkl").exists()
