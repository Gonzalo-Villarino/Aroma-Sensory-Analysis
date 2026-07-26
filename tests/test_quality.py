import pytest

from sensory_rag.quality import RepeatabilityRecord, summarize_repeatability


def test_repeatability_monitoring_prioritizes_low_consistency() -> None:
    records = [
        RepeatabilityRecord("P01", "LM_1", 0.9),
        RepeatabilityRecord("P01", "LM_2", 0.8),
        RepeatabilityRecord("P02", "LM_1", 0.85),
        RepeatabilityRecord("P02", "LM_2", 0.75),
        RepeatabilityRecord("P03", "LM_1", 0.2),
        RepeatabilityRecord("P03", "LM_2", 0.1),
    ]
    summaries = summarize_repeatability(records)
    assert summaries[0].panelist_id == "P03"
    assert summaries[0].quality_flag == "review"
    assert summaries[-1].quality_flag == "typical"


def test_invalid_jaccard_is_rejected() -> None:
    with pytest.raises(ValueError, match="between 0 and 1"):
        summarize_repeatability([RepeatabilityRecord("P01", "LM_1", 1.2)])
