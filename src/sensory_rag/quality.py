"""Repeatability feature engineering and explainable quality monitoring."""

from __future__ import annotations

import math
import statistics
from collections import defaultdict
from dataclasses import dataclass
from typing import Iterable


@dataclass(frozen=True)
class RepeatabilityRecord:
    """One panelist-by-sample repeatability observation."""

    panelist_id: str
    sample_id: str
    jaccard: float


@dataclass(frozen=True)
class PanelistQuality:
    """Engineered features and an explainable review priority."""

    panelist_id: str
    n_samples: int
    mean_jaccard: float
    median_jaccard: float
    pct_at_least_half: float
    variability: float
    anomaly_score: float
    quality_flag: str


def summarize_repeatability(
    records: Iterable[RepeatabilityRecord],
) -> list[PanelistQuality]:
    """Create panelist features and robust, cohort-relative anomaly scores.

    The score is deterministic and explainable: lower median repeatability and
    higher within-panelist variability increase review priority. It is a
    quality-monitoring signal, not a judgment about an individual.
    """

    grouped: dict[str, list[float]] = defaultdict(list)
    for record in records:
        if not 0 <= record.jaccard <= 1:
            raise ValueError("Jaccard values must be between 0 and 1.")
        grouped[record.panelist_id].append(float(record.jaccard))

    if not grouped:
        return []

    raw = []
    for panelist_id, values in sorted(grouped.items()):
        raw.append(
            {
                "panelist_id": panelist_id,
                "n_samples": len(values),
                "mean": statistics.fmean(values),
                "median": statistics.median(values),
                "pct_half": sum(value >= 0.5 for value in values) / len(values),
                "variability": statistics.pstdev(values) if len(values) > 1 else 0.0,
            }
        )

    cohort_median = statistics.median(item["median"] for item in raw)
    cohort_mad = statistics.median(
        abs(item["median"] - cohort_median) for item in raw
    )
    scale = max(1.4826 * cohort_mad, 0.05)

    output = []
    for item in raw:
        low_repeatability = max(0.0, (cohort_median - item["median"]) / scale)
        score = low_repeatability + item["variability"]
        flag = "review" if score >= 2 else "monitor" if score >= 1 else "typical"
        output.append(
            PanelistQuality(
                panelist_id=str(item["panelist_id"]),
                n_samples=int(item["n_samples"]),
                mean_jaccard=round(float(item["mean"]), 4),
                median_jaccard=round(float(item["median"]), 4),
                pct_at_least_half=round(float(item["pct_half"]), 4),
                variability=round(float(item["variability"]), 4),
                anomaly_score=round(float(score), 4),
                quality_flag=flag,
            )
        )
    return sorted(output, key=lambda item: item.anomaly_score, reverse=True)


def benchmark_isolation_forest(
    summaries: list[PanelistQuality],
    contamination: float = 0.1,
    random_state: int = 42,
) -> list[dict[str, float | str]]:
    """Optionally benchmark an Isolation Forest against the robust baseline."""

    if not 0 < contamination <= 0.5:
        raise ValueError("Contamination must be in (0, 0.5].")
    if len(summaries) < 4:
        raise ValueError("At least four panelists are required for ML benchmarking.")

    try:
        from sklearn.ensemble import IsolationForest
    except ImportError as exc:
        raise RuntimeError("Install the 'ml' extra to run Isolation Forest.") from exc

    features = [
        [
            item.mean_jaccard,
            item.median_jaccard,
            item.pct_at_least_half,
            item.variability,
        ]
        for item in summaries
    ]
    model = IsolationForest(
        contamination=contamination,
        random_state=random_state,
        n_estimators=200,
    )
    predictions = model.fit_predict(features)
    scores = [-float(score) for score in model.score_samples(features)]
    return [
        {
            "panelist_id": summary.panelist_id,
            "isolation_score": round(score, 4),
            "isolation_flag": "review" if prediction == -1 else "typical",
        }
        for summary, score, prediction in zip(
            summaries, scores, predictions, strict=True
        )
    ]
