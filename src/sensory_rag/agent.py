"""A transparent agentic workflow for evidence-grounded scientific answers."""

from __future__ import annotations

import re
from dataclasses import dataclass

from .retrieval import SearchResult, ScientificIndex


ENTITY_PATTERNS = {
    "statistical_method": re.compile(
        r"\b(?:mixed-effects?|logistic|regression|FDR|odds ratio|chi-squared|t-test)\b",
        re.IGNORECASE,
    ),
    "sensory_term": re.compile(
        r"\b(?:aroma|sensory|panelist|CATA|floral|fruity|citrus|resinous)\b",
        re.IGNORECASE,
    ),
    "timepoint": re.compile(r"\bT[12]\b", re.IGNORECASE),
}


@dataclass(frozen=True)
class AgentAnswer:
    """Auditable output from the retrieve-evaluate-answer workflow."""

    answer: str
    citations: list[str]
    confidence: float
    entities: dict[str, list[str]]
    steps: list[str]


class ScientificRAGAgent:
    """Retrieve evidence, assess coverage, and compose a cited answer."""

    def __init__(self, index: ScientificIndex, minimum_score: float = 0.05) -> None:
        self.index = index
        self.minimum_score = minimum_score

    def answer(self, question: str, top_k: int = 4) -> AgentAnswer:
        steps = ["validated_query", "retrieved_evidence"]
        results = self.index.search(question, top_k=top_k)
        usable = [result for result in results if result.score >= self.minimum_score]
        steps.append("evaluated_evidence_coverage")

        if not usable:
            return AgentAnswer(
                answer=(
                    "I could not find sufficiently relevant evidence in the indexed "
                    "sources. Add appropriate documents or reformulate the question."
                ),
                citations=[],
                confidence=0.0,
                entities={},
                steps=steps + ["abstained"],
            )

        entities = _extract_entities(usable)
        evidence_lines = [
            f"{_compact(result.document.text)} [{_citation(result)}]"
            for result in usable
        ]
        confidence = min(1.0, sum(result.score for result in usable) / len(usable))
        steps.append("composed_grounded_answer")
        return AgentAnswer(
            answer=(
                f"Evidence relevant to “{question}”:\n- "
                + "\n- ".join(evidence_lines)
            ),
            citations=[_citation(result) for result in usable],
            confidence=round(confidence, 3),
            entities=entities,
            steps=steps,
        )


def _extract_entities(results: list[SearchResult]) -> dict[str, list[str]]:
    combined = " ".join(result.document.text for result in results)
    return {
        label: sorted({match.group(0) for match in pattern.finditer(combined)})
        for label, pattern in ENTITY_PATTERNS.items()
        if pattern.search(combined)
    }


def _citation(result: SearchResult) -> str:
    return f"{result.document.source}#chunk-{result.document.chunk_id}"


def _compact(text: str, limit: int = 280) -> str:
    compact = " ".join(text.split())
    return compact if len(compact) <= limit else compact[: limit - 1].rstrip() + "…"
