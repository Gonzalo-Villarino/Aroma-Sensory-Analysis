from fastapi.testclient import TestClient

from sensory_rag.api import app, index


client = TestClient(app)


def test_health_and_query_workflow(tmp_path) -> None:
    (tmp_path / "study.md").write_text(
        "A mixed-effects logistic model compared sensory selections at T2 and T1.",
        encoding="utf-8",
    )

    health = client.get("/health")
    assert health.status_code == 200

    indexed = client.post("/index", json={"root": str(tmp_path)})
    assert indexed.status_code == 200
    assert indexed.json()["indexed_chunks"] == 1

    response = client.post(
        "/query",
        json={"question": "Which model compared T2 and T1?", "top_k": 1},
    )
    assert response.status_code == 200
    assert response.json()["citations"] == ["study.md#chunk-0"]
    index.documents.clear()
    index.vectors.clear()


def test_query_requires_an_index() -> None:
    index.documents.clear()
    index.vectors.clear()
    response = client.post("/query", json={"question": "What model was used?"})
    assert response.status_code == 409


def test_repeatability_quality_endpoint() -> None:
    response = client.post(
        "/quality/repeatability",
        json={
            "records": [
                {"panelist_id": "P01", "sample_id": "LM_1", "jaccard": 0.9},
                {"panelist_id": "P01", "sample_id": "LM_2", "jaccard": 0.8},
                {"panelist_id": "P02", "sample_id": "LM_1", "jaccard": 0.2},
                {"panelist_id": "P02", "sample_id": "LM_2", "jaccard": 0.1},
            ]
        },
    )
    assert response.status_code == 200
    assert response.json()["panelists"][0]["panelist_id"] == "P02"
