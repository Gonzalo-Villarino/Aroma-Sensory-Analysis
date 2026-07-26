# Sensory Science Analytics and Scientific RAG

An applied data-science portfolio combining reproducible sensory statistics in
R with a citation-grounded scientific retrieval API in Python.

The project demonstrates how research prototypes can be translated into
testable analytical components while keeping the statistical and AI layers
auditable. No private research data are included.

## Capabilities

### Statistical analysis in R

- Cleaning and reshaping CATA sensory-panel responses
- Mixed-effects logistic models with panelist and sample random effects
- Odds ratios, confidence intervals, and Benjamini–Hochberg FDR correction
- Publication-ready forest plots and automated Excel/CSV reporting
- Defensive input validation and model-failure reporting
- T1–T2 panelist repeatability using Jaccard similarity
- Sample-difficulty adjustment and blinded panelist quality summaries

### Scientific NLP and RAG in Python

- Source-aware document ingestion and overlapping text chunking
- Tokenization and deterministic local vector retrieval
- Optional Hugging Face Sentence-Transformers embeddings
- Lightweight named-entity extraction for methods, sensory terms, and timepoints
- Agentic retrieve → evaluate → answer workflow with abstention
- Inline source citations, confidence reporting, and auditable workflow steps
- FastAPI service, Pydantic validation, tests, and Docker packaging
- Explainable repeatability monitoring with an optional Isolation Forest benchmark

This is a portfolio prototype intended to demonstrate the architecture and
evaluation principles behind scientific RAG. It is not represented as a
production deployment.

## Architecture

```text
Research files
     │
     ├── R statistical workflows ──> tables + forest plots
     │
     └── Python ingestion
             └── chunk + tokenize
                    └── vector index
                           └── retrieve evidence
                                  └── evaluate coverage
                                         └── cited answer / abstain
```

## Repository structure

```text
R/
  Tabel3.R                 category-level mixed-effects model and tables
  Fig_06_forestPlot.R      mixed-effects model and forest plot
  Fig_06_07_repeatability.R Jaccard repeatability and panelist QC figures
src/sensory_rag/
  retrieval.py             chunking, embeddings, and vector search
  agent.py                 agentic grounded-answer workflow and entity extraction
  api.py                   FastAPI service
  quality.py               repeatability features and anomaly monitoring
tests/
  test_rag.py              retrieval, citation, entity, and abstention tests
```

## Run the R analyses

Install the required packages:

```r
install.packages(c(
  "readxl", "dplyr", "tidyr", "stringr", "purrr",
  "ggplot2", "lme4", "broom.mixed", "writexl"
))
```

Run the table and forest-plot workflows with local input files:

```bash
Rscript R/Tabel3.R Raw_Data_T1.xlsx Raw_Data_T2.xlsx outputs
Rscript R/Fig_06_forestPlot.R Raw_Data_T1.xlsx Raw_Data_T2.xlsx outputs
Rscript R/Fig_06_07_repeatability.R \
  T1.xlsx T2.xlsx mapping.xlsx jaccard_panelist.xlsx outputs
```

Expected input columns include `Your name` and sensory-question columns
containing identifiers such as `LM_001`. Raw files are intentionally excluded
from version control.

## Run the API

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e '.[test]'
uvicorn sensory_rag.api:app --reload
```

Build an index and ask a question:

```bash
curl -X POST http://localhost:8000/index \
  -H 'Content-Type: application/json' \
  -d '{"root":"."}'

curl -X POST http://localhost:8000/query \
  -H 'Content-Type: application/json' \
  -d '{"question":"Which mixed-effects model compares T2 with T1?","top_k":3}'
```

Interactive API documentation is available at
`http://localhost:8000/docs`.

### Repeatability quality monitoring

The R workflow measures exact T1–T2 agreement using Jaccard similarity. The
Python service turns those repeatability observations into explainable
panelist-level features and cohort-relative review flags:

```bash
curl -X POST http://localhost:8000/quality/repeatability \
  -H 'Content-Type: application/json' \
  -d '{
    "records":[
      {"panelist_id":"P01","sample_id":"LM_001","jaccard":0.85},
      {"panelist_id":"P01","sample_id":"LM_002","jaccard":0.75},
      {"panelist_id":"P02","sample_id":"LM_001","jaccard":0.25},
      {"panelist_id":"P02","sample_id":"LM_002","jaccard":0.10}
    ]
  }'
```

For an unsupervised ML comparison, install `pip install -e '.[ml]'` and send
`"benchmark_ml": true`. The API then benchmarks the transparent robust score
against a reproducible scikit-learn Isolation Forest.

Odds ratios are intentionally kept separate: `Tabel3.R` and
`Fig_06_forestPlot.R` model category selection using mixed-effects logistic
regression, whereas `Fig_06_07_repeatability.R` measures repeatability using
Jaccard similarity.

### Hugging Face embeddings

The default hashing embedder is deterministic, fast, offline, and suitable for
tests. To use semantic embeddings:

```bash
pip install -e '.[semantic]'
EMBEDDING_BACKEND=huggingface uvicorn sensory_rag.api:app
```

The configured model is
`sentence-transformers/all-MiniLM-L6-v2`.

## Tests

```bash
pip install -e '.[test]'
pytest
```

## Responsible use

- Answers are restricted to retrieved evidence and include source citations.
- The agent abstains when retrieval scores do not meet the evidence threshold.
- Confidence is a retrieval indicator, not a calibrated probability of truth.
- Human scientific review remains required before publication or decisions.
