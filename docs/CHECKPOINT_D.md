# Checkpoint D — Semantic model evaluation

**Status.** Complete and submitted for Checkpoint D approval. Steps 0–4 are
implemented; the full suite is **373 passed**. Planning, execution, dialogue,
confidence orchestration and the Streamlit frontend are unchanged.

The rules layer remains the only classification path used by `interpret_query`.
No model is loaded, selected or scored during a query, and no confidence gate is
introduced here (that is Step 5 / Checkpoint E).

## 1. What was added

* `excel_assistant/training/dataset.py` — JSONL loading, strict duplicate/label
  validation, order-independent SHA-256 fingerprint and deterministic
  stratified splitting.
* `excel_assistant/training/classifier.py` — TF-IDF + logistic regression and
  optional local sentence-transformer embeddings + logistic regression.
* `excel_assistant/training/evaluation.py` — training orchestration, held-out
  metrics, stratified cross-validation, probe scoring, artifact persistence and
  mismatch checks.
* `excel_assistant/schemas/training.py` — versioned metadata, evaluation report,
  probe slice and cross-validation contracts.
* `excel_assistant/training/artifacts.py` — paths, config/feature hashes,
  metadata and library versions.
* CLI commands `train-intent` and `evaluate-intent`.

## 2. Datasets

| File | Purpose | Rows | Balance |
|---|---|---|---|
| `backend/data/intent_training.jsonl` | Fitting and held-out split | 450 | 50 per intent |
| `backend/data/intent_probe.jsonl` | Handcrafted paraphrase evaluation | 72 | 8 per intent |

Both cover all nine intents (`aggregate`, `filter_rows`, `sort_rows`,
`formula_write`, `schema_query`, `lookup`, `create_chart`, `pivot_summary`,
`unknown`). The two files have no overlapping query text, both case-folded and
exact. Duplicate text, unknown labels and any label with fewer than two examples
are rejected by `load_intent_dataset`.

Fingerprints:

* training: `4ac8736224c3efe40e9ea979e83b32616ba9f571ae525328f7c15e400b35a625`
* probe: `deff71108bad4152b57c20866de48342be5ed1063f345595969b09dd8a41f9bf`

## 3. Reproduction

From `backend/`, with the offline environment defaults left untouched:

```powershell
$env:PYTHONIOENCODING='utf-8'
..\.venv\Scripts\python.exe -m excel_assistant.cli train-intent --model tfidf
..\.venv\Scripts\python.exe -m excel_assistant.cli train-intent --model embedding
..\.venv\Scripts\python.exe -m excel_assistant.cli evaluate-intent --model tfidf
..\.venv\Scripts\python.exe -m excel_assistant.cli evaluate-intent --model embedding
```

`--no-cv` skips cross-validation, `--no-persist` evaluates without writing
files. The embedding command requires a locally cached
`sentence-transformers/all-MiniLM-L6-v2`; a missing cache raises
`ModelUnavailableError` and never triggers a download.

Generated (git-ignored) artefacts:

| Kind | Path |
|---|---|
| TF-IDF model | `backend/models/intent_tfidf.joblib` |
| Embedding model | `backend/models/intent_embedding.joblib` |
| TF-IDF report | `backend/reports/tfidf_logistic_regression_evaluation.json` |
| Embedding report | `backend/reports/embedding_logistic_regression_evaluation.json` |

## 4. Measured results

Common configuration: seed 42, 20% stratified held-out split (360 train / 90
test), 5-fold stratified cross-validation, balanced logistic regression
(`C=4.0`, `max_iter=2000`, LBFGS).

| Model | Held-out accuracy | Held-out macro F1 | CV accuracy | CV macro F1 | Probe accuracy | Probe macro F1 |
|---|---|---|---|---|---|---|
| TF-IDF + LR (word + `char_wb`) | 91.11% | 90.96% | 92.22% ± 1.11% | 91.87% | 69.44% | 70.64% |
| Embedding + LR | 95.56% | 95.53% | 95.33% ± 2.28% | 95.34% | 79.17% | 79.49% |

Artefact hashes:

| Model | Dataset hash (prefix) | Config hash |
|---|---|---|
| TF-IDF | `4ac87362…` | `281a0a03327503daba909a27afd880b24b58f18691d16f87f80192cb0c499f58` |
| Embedding | `4ac87362…` | `037cdafb9f2e71b2d06d73cb0fc601b58dad4bc9f5c2cbeaf732c88ecc27e0d2` |

Metadata records `artifact_version=1`, 360 training examples, 40 per label,
seed 42 and library versions (scikit-learn 1.6.1, joblib 1.5.0, numpy 2.0.2,
pydantic 2.13.3).

### Interpretation

* The embedding model is consistently stronger, especially on paraphrases, and
  is the preferred optional candidate for Step 5.
* The held-out/probe gap (≈22 points for TF-IDF, ≈16 points for embeddings) is
  the template-overfitting gap. It is reported rather than hidden.
* Probe weak spots: `sort_rows` (37.5% recall for embeddings) and the
  filter/lookup boundary (62.5% recall each). `create_chart` and `unknown`
  reach 100% recall for embeddings.
* Neither model is wired into the query path. Rules-first precision is retained.

## 5. Acceptance criteria

| # | Criterion | Result | Evidence |
|---|---|---|---|
| D1 | Committed, balanced, disjoint training and probe datasets | **Pass** | `test_committed_training_dataset_is_complete`, `test_committed_probe_dataset_is_balanced_and_disjoint` |
| D2 | Strict dataset validation and order-independent fingerprints | **Pass** | duplicate/unknown/malformed/thin/coverage tests in `tests/unit/test_training_dataset.py` |
| D3 | Deterministic stratified split and cross-validation | **Pass** | `test_stratified_split_is_deterministic_and_covers_every_label`, `test_tfidf_training_is_deterministic` |
| D4 | Both offline classifiers fit, predict and round-trip through joblib | **Pass** | `tests/unit/test_training_classifier.py`, `test_embedding_training_persists_and_rescores_with_same_embedder` |
| D5 | Reports contain held-out, CV and probe metrics with valid shapes | **Pass** | `tests/unit/test_training_schemas.py`, `test_tfidf_training_persists_reproducible_artifacts` |
| D6 | Artefacts reject dataset/config drift and bad versions | **Pass** | `test_evaluation_rejects_a_different_dataset`, `test_evaluation_rejects_a_different_configuration`, artifact-version tests |
| D7 | CLI train/evaluate commands emit typed JSON and persist artefacts | **Pass** | `tests/unit/test_cli_training.py`, persisted files listed in §3 |
| D8 | Import and training setup stay offline and lightweight | **Pass** | `tests/architecture/test_training_offline.py`, socket-blocked subprocesses |
| D9 | Rules remain first; no model in `interpret_query` and no confidence gate | **Pass** | `test_training_import_is_offline_and_lightweight` (rules output unchanged), code review of `nlu/` |
| D10 | Full suite passes | **Pass** | **373 passed in 10.98s** |

New Step 4 cases: **54** (46 unit, 6 integration, 2 architecture), taking the
suite from 319 to 373.

## 6. Known limitations declared at this checkpoint

* The training set is template-generated, so high held-out scores overstate
  robustness. The probe score is the honest baseline.
* The probe has only eight examples per intent; per-class probe numbers are
  indicative, not a stable estimate.
* English only; no LLM, no network fallback, no automatic provisioning.
* The sentence-transformer path depends on a locally provisioned model and
  fails closed with a typed error when absent.
* Step 4 does not add model selection, thresholds, clarification payloads,
  planning, formula generation, execution or UI. Those remain later steps.

## 7. Next step

Step 5: confidence orchestration — rules first, model candidates second,
threshold/gap policy, ambiguity detection and HITL clarification payloads. Work
stops here for **Checkpoint D approval**.
