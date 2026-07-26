from sensory_rag.agent import ScientificRAGAgent
from sensory_rag.retrieval import Document, ScientificIndex, chunk_text


def test_chunking_preserves_source_and_overlap() -> None:
    chunks = chunk_text(" ".join(f"word{i}" for i in range(30)), "paper.txt", 10)
    assert len(chunks) > 3
    assert all(chunk.source == "paper.txt" for chunk in chunks)
    assert chunks[0].chunk_id == 0


def test_agent_returns_traceable_evidence() -> None:
    index = ScientificIndex()
    index.build(
        [
            Document(
                "A mixed-effects logistic model estimated T2 versus T1 odds ratios.",
                "R/Tabel3.R",
            ),
            Document("The citrus aroma category was evaluated by panelists.", "notes.md"),
        ]
    )
    result = ScientificRAGAgent(index, minimum_score=0.0).answer(
        "Which statistical model compares T2 with T1?", top_k=1
    )
    assert result.citations == ["R/Tabel3.R#chunk-0"]
    assert "mixed-effects" in result.entities["statistical_method"]
    assert result.steps[-1] == "composed_grounded_answer"


def test_agent_abstains_without_evidence() -> None:
    index = ScientificIndex()
    index.build([Document("floral sensory profile", "sensory.txt")])
    result = ScientificRAGAgent(index, minimum_score=0.9).answer(
        "How does Keycloak authentication work?"
    )
    assert result.confidence == 0.0
    assert result.steps[-1] == "abstained"
