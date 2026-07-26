"""Document preprocessing, embedding, and evidence retrieval."""

from __future__ import annotations

import hashlib
import math
import re
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol, Sequence


TOKEN_PATTERN = re.compile(r"[A-Za-z][A-Za-z0-9_-]{1,}")


@dataclass(frozen=True)
class Document:
    """A source document or chunk with traceable metadata."""

    text: str
    source: str
    chunk_id: int = 0


@dataclass(frozen=True)
class SearchResult:
    """One ranked evidence item."""

    document: Document
    score: float


class Embedder(Protocol):
    """Interface shared by local and Hugging Face embedders."""

    def encode(self, texts: Sequence[str]) -> list[list[float]]:
        ...


class HashingEmbedder:
    """Dependency-free semantic baseline based on hashed token features."""

    def __init__(self, dimensions: int = 512) -> None:
        self.dimensions = dimensions

    def encode(self, texts: Sequence[str]) -> list[list[float]]:
        return [self._encode_one(text) for text in texts]

    def _encode_one(self, text: str) -> list[float]:
        vector = [0.0] * self.dimensions
        counts = Counter(token.lower() for token in TOKEN_PATTERN.findall(text))
        for token, count in counts.items():
            digest = hashlib.blake2b(token.encode("utf-8"), digest_size=8).digest()
            index = int.from_bytes(digest, "big") % self.dimensions
            vector[index] += 1.0 + math.log(count)
        return _normalize(vector)


class HuggingFaceEmbedder:
    """Sentence-Transformers adapter loaded only when explicitly selected."""

    def __init__(self, model_name: str = "sentence-transformers/all-MiniLM-L6-v2") -> None:
        try:
            from sentence_transformers import SentenceTransformer
        except ImportError as exc:
            raise RuntimeError(
                "Install the 'semantic' extra to use Hugging Face embeddings."
            ) from exc
        self.model = SentenceTransformer(model_name)

    def encode(self, texts: Sequence[str]) -> list[list[float]]:
        vectors = self.model.encode(list(texts), normalize_embeddings=True)
        return [vector.tolist() for vector in vectors]


def chunk_text(text: str, source: str, words_per_chunk: int = 180) -> list[Document]:
    """Split text into overlapping, source-traceable chunks."""

    words = text.split()
    if not words:
        return []
    overlap = max(1, words_per_chunk // 5)
    step = max(1, words_per_chunk - overlap)
    return [
        Document(
            text=" ".join(words[start : start + words_per_chunk]),
            source=source,
            chunk_id=chunk_id,
        )
        for chunk_id, start in enumerate(range(0, len(words), step))
    ]


def load_text_documents(root: Path) -> list[Document]:
    """Load safe text formats from a directory without exposing private raw data."""

    supported = {".md", ".txt", ".csv", ".r", ".py"}
    documents: list[Document] = []
    for path in sorted(root.rglob("*")):
        if path.is_file() and path.suffix.lower() in supported and ".git" not in path.parts:
            text = path.read_text(encoding="utf-8", errors="replace")
            documents.extend(chunk_text(text, str(path.relative_to(root))))
    return documents


class ScientificIndex:
    """In-memory vector index suitable for reproducible prototypes and tests."""

    def __init__(self, embedder: Embedder | None = None) -> None:
        self.embedder = embedder or HashingEmbedder()
        self.documents: list[Document] = []
        self.vectors: list[list[float]] = []

    def build(self, documents: Sequence[Document]) -> int:
        self.documents = list(documents)
        self.vectors = self.embedder.encode([document.text for document in documents])
        return len(self.documents)

    def search(self, query: str, top_k: int = 4) -> list[SearchResult]:
        if not self.documents:
            return []
        query_vector = self.embedder.encode([query])[0]
        ranked = sorted(
            (
                SearchResult(document=document, score=_dot(query_vector, vector))
                for document, vector in zip(self.documents, self.vectors, strict=True)
            ),
            key=lambda result: result.score,
            reverse=True,
        )
        return ranked[: max(1, top_k)]


def _normalize(vector: list[float]) -> list[float]:
    norm = math.sqrt(sum(value * value for value in vector))
    return vector if norm == 0 else [value / norm for value in vector]


def _dot(left: Sequence[float], right: Sequence[float]) -> float:
    return float(sum(a * b for a, b in zip(left, right, strict=True)))
