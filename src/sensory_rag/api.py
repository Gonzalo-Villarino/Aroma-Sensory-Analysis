"""FastAPI service for indexing and querying scientific project documents."""

from __future__ import annotations

import os
from pathlib import Path

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field

from .agent import AgentAnswer, ScientificRAGAgent
from .quality import (
    PanelistQuality,
    RepeatabilityRecord,
    benchmark_isolation_forest,
    summarize_repeatability,
)
from .retrieval import HuggingFaceEmbedder, ScientificIndex, load_text_documents


class IndexRequest(BaseModel):
    root: str = Field(default=".", description="Repository-relative directory to index")


class QueryRequest(BaseModel):
    question: str = Field(min_length=3, max_length=2_000)
    top_k: int = Field(default=4, ge=1, le=10)


class RepeatabilityItem(BaseModel):
    panelist_id: str = Field(min_length=1)
    sample_id: str = Field(min_length=1)
    jaccard: float = Field(ge=0, le=1)


class QualityRequest(BaseModel):
    records: list[RepeatabilityItem] = Field(min_length=1)
    benchmark_ml: bool = False
    contamination: float = Field(default=0.1, gt=0, le=0.5)


class QualityResponse(BaseModel):
    method: str
    panelists: list[PanelistQuality]
    ml_benchmark: list[dict[str, float | str]] | None = None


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


@app.post("/quality/repeatability", response_model=QualityResponse)
def repeatability_quality(request: QualityRequest) -> QualityResponse:
    records = [
        RepeatabilityRecord(
            panelist_id=item.panelist_id,
            sample_id=item.sample_id,
            jaccard=item.jaccard,
        )
        for item in request.records
    ]
    summaries = summarize_repeatability(records)
    benchmark = None
    method = "robust cohort-relative monitoring"
    if request.benchmark_ml:
        try:
            benchmark = benchmark_isolation_forest(
                summaries, contamination=request.contamination
            )
            method += " + Isolation Forest benchmark"
        except (RuntimeError, ValueError) as exc:
            raise HTTPException(status_code=422, detail=str(exc)) from exc
    return QualityResponse(
        method=method,
        panelists=summaries,
        ml_benchmark=benchmark,
    )
