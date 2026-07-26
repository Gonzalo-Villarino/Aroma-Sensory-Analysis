"""FastAPI service for indexing and querying scientific project documents."""

from __future__ import annotations

import os
from pathlib import Path

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field

from .agent import AgentAnswer, ScientificRAGAgent
from .retrieval import HuggingFaceEmbedder, ScientificIndex, load_text_documents


class IndexRequest(BaseModel):
    root: str = Field(default=".", description="Repository-relative directory to index")


class QueryRequest(BaseModel):
    question: str = Field(min_length=3, max_length=2_000)
    top_k: int = Field(default=4, ge=1, le=10)


app = FastAPI(
    title="Sensory Science RAG API",
    version="0.1.0",
    description="Evidence-grounded retrieval for reproducible sensory research.",
)


def _make_index() -> ScientificIndex:
    if os.getenv("EMBEDDING_BACKEND", "hashing").lower() == "huggingface":
        return ScientificIndex(HuggingFaceEmbedder())
    return ScientificIndex()


index = _make_index()
agent = ScientificRAGAgent(index)


@app.get("/health")
def health() -> dict[str, object]:
    return {"status": "ok", "indexed_chunks": len(index.documents)}


@app.post("/index")
def build_index(request: IndexRequest) -> dict[str, int]:
    root = Path(request.root).resolve()
    if not root.is_dir():
        raise HTTPException(status_code=400, detail="Index root must be a directory.")
    count = index.build(load_text_documents(root))
    return {"indexed_chunks": count}


@app.post("/query", response_model=AgentAnswer)
def query(request: QueryRequest) -> AgentAnswer:
    if not index.documents:
        raise HTTPException(status_code=409, detail="Build the index before querying.")
    return agent.answer(request.question, top_k=request.top_k)
