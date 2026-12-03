# Excel Assistant

Offline-capable, natural-language assistant for Excel workbooks. It understands
English instructions, resolves them against the actual workbook structure,
plans operations as a validated AST, generates Excel formulas, computes results
independently, and writes safely to an output workbook.

> **Current status: Steps 0–6 locked; Steps 7–8 complete and approved;
> Step 8.1 correctness and reliability hardening complete; Step 6.1
> aggregate-plus-sort plan-shape hardening complete; Phases 1–4 implemented;
> Step 9 Streamlit frontend complete.**
> Contracts, configuration, workbook loading, merged/multi-row header
> resolution, schema extraction, the negation-safe rules-first NLU layer,
> offline semantic-model evaluation, calibrated rules-first confidence
> orchestration, deterministic operation planning with a validated hand-off,
> formula generation, independent evaluation, preflight reporting, safe
> workbook writing, static charts, static pivot summaries and a versioned
> `PivotRecipe`, one end-to-end library facade and a thin Streamlit frontend
> are implemented and tested
> (**1378 passed; 3 opt-in live-browser tests are skipped by default**).
> Step 7 admits only proven `ValidatedPlan` issued by `validate_plan()`; no raw
> plan, unproven token or natural-language input reaches execution, and Step 8
> adds no second interpretation path.
> See
> [`docs/CHECKPOINT_A.md`](docs/CHECKPOINT_A.md),
> [`docs/CHECKPOINT_B.md`](docs/CHECKPOINT_B.md),
> [`docs/CHECKPOINT_C.md`](docs/CHECKPOINT_C.md),
> [`docs/CHECKPOINT_D.md`](docs/CHECKPOINT_D.md),
> [`docs/CHECKPOINT_E.md`](docs/CHECKPOINT_E.md),
> [`docs/CHECKPOINT_F.md`](docs/CHECKPOINT_F.md),
> [`docs/CHECKPOINT_G.md`](docs/CHECKPOINT_G.md) and
> [`docs/CHECKPOINT_H.md`](docs/CHECKPOINT_H.md).
> The initial audit and its completed remediation are recorded in
> [`docs/STEP6_ENGINEERING_AUDIT.md`](docs/STEP6_ENGINEERING_AUDIT.md) and
> [`docs/STEP6_READINESS_RE_AUDIT.md`](docs/STEP6_READINESS_RE_AUDIT.md).
> The Step 7 blocker audit, remediation and fresh approval audit are recorded in
> [`docs/STEP7_READINESS_AUDIT.md`](docs/STEP7_READINESS_AUDIT.md) and
> [`docs/STEP7_READINESS_RE_AUDIT.md`](docs/STEP7_READINESS_RE_AUDIT.md).
> Post-approval Step 8.1 response-contract and reliability hardening is recorded
> in [`docs/STEP8_1_HARDENING.md`](docs/STEP8_1_HARDENING.md).
> The follow-up Step 6.1 aggregate-plus-sort plan-shape remediation is recorded
> in
> [`docs/STEP6_1_PLAN_SHAPE_HARDENING.md`](docs/STEP6_1_PLAN_SHAPE_HARDENING.md).
> The Step 9 Streamlit consumer and its boundary guards are recorded in
> [`docs/STEP9_STREAMLIT_FRONTEND.md`](docs/STEP9_STREAMLIT_FRONTEND.md).
> The shipped Phase 4 static-pivot contract and verification record is in
> [`docs/PHASE4_STATIC_PIVOTS.md`](docs/PHASE4_STATIC_PIVOTS.md).

## Layout

```
excell/
├── backend/
│   ├── excel_assistant/
│   │   ├── config.py          # all thresholds, aliases, paths, phase caps
│   │   ├── errors.py          # typed exception hierarchy
│   │   ├── enums.py           # cross-cutting enums
│   │   ├── normalization.py   # shared header/cell text normalization
│   │   ├── runtime/           # capability detection + model registry
│   │   ├── schemas/           # Pydantic v2 contracts (workbook, NLU, AST, dialogue, execution, API)
│   │   ├── formula/           # function registry, AST → formula emitter, linter
│   │   ├── llm/               # disabled provider stub
│   │   ├── workbook/          # safe loader, header resolution, schema extraction
│   │   ├── nlu/               # preprocessing, negation, conditions, entities, rules
│   │   ├── training/          # offline dataset, classifiers, evaluation, artefacts
│   │   ├── confidence/        # calibration, local fallback, rules-first orchestration
│   │   ├── planning/          # deterministic AST planner, resolver, validator
│   │   ├── execution/         # validated executor, evaluator, preflight, safe writer
│   │   ├── pipeline.py        # end-to-end facade returning AssistantResponse
│   │   └── dialogue/          # clarification contracts; resume flows deferred
│   ├── data/                  # excel_functions.json, intent training + probe sets
│   ├── models/                # joblib artefacts + calibration bundle (generated, git-ignored)
│   ├── reports/               # evaluation reports (generated, git-ignored)
│   └── tests/                 # unit / integration / performance / architecture
├── docs/                      # architecture, decisions, fidelity limitations
└── frontend/                  # Streamlit frontend (Step 9)
```

## Setup

Windows (PowerShell):

```powershell
python -m venv .venv --system-site-packages
.\.venv\Scripts\python.exe -m pip install -e ".\backend" --no-build-isolation
.\.venv\Scripts\python.exe -m pip install -e ".\backend[nlp]"      # optional NLP extras
.\.venv\Scripts\python.exe -m pip install -e ".\backend[ui]"       # optional Streamlit frontend
.\.venv\Scripts\python.exe -m spacy download en_core_web_sm       # setup-time only
```

macOS/Linux (`bash`/`sh`):

```bash
python3 -m venv .venv --system-site-packages
.venv/bin/python -m pip install -e "./backend" --no-build-isolation
.venv/bin/python -m pip install -e "./backend[nlp]"      # optional NLP extras
.venv/bin/python -m pip install -e "./backend[ui]"       # optional Streamlit frontend
.venv/bin/python -m spacy download en_core_web_sm       # setup-time only
```

Model provisioning is a **setup/admin action**. Application processes never
download models: the package sets `HF_HUB_OFFLINE=1`,
`TRANSFORMERS_OFFLINE=1`, `HF_HUB_DISABLE_TELEMETRY=1` and
`HF_HUB_DISABLE_IMPLICIT_TOKEN=1` at import time (unless an administrator
explicitly overrides them for a provisioning command).

To provision the sentence-transformers model once (network required):

Windows (PowerShell):

```powershell
$env:HF_HUB_OFFLINE='0'; $env:TRANSFORMERS_OFFLINE='0'
.\.venv\Scripts\python.exe -c "from sentence_transformers import SentenceTransformer; SentenceTransformer('sentence-transformers/all-MiniLM-L6-v2', device='cpu')"
```

macOS/Linux:

```bash
HF_HUB_OFFLINE=0 TRANSFORMERS_OFFLINE=0 \
  .venv/bin/python -c "from sentence_transformers import SentenceTransformer; SentenceTransformer('sentence-transformers/all-MiniLM-L6-v2', device='cpu')"
```

After provisioning, `python -m excel_assistant.cli doctor` reports
`spacy-model` and `sentence-transformer-model` as available, and runtime loads
use the local cache only.

## Tests

Windows (PowerShell), from the repository root:

```powershell
cd backend
$env:PYTHONIOENCODING='utf-8'; ..\.venv\Scripts\python.exe -B -m pytest -q -p no:cacheprovider -o addopts=""
```

macOS/Linux, from the repository root:

```bash
cd backend
PYTHONIOENCODING=utf-8 ../.venv/bin/python -B -m pytest -q -p no:cacheprovider -o addopts=""
```

The pinned `-B`, `-p no:cacheprovider` and empty `addopts` keep the documented
suite reproducible across developer configurations. Paths in examples use the
host platform separator; Python APIs accept either separator.

## Diagnostics

```powershell
cd backend
..\.venv\Scripts\python.exe -m excel_assistant.cli doctor
..\.venv\Scripts\python.exe -m excel_assistant.cli version
..\.venv\Scripts\python.exe -m excel_assistant.cli schema "C:\path\workbook.xlsx"
..\.venv\Scripts\python.exe -m excel_assistant.cli train-intent --model tfidf
..\.venv\Scripts\python.exe -m excel_assistant.cli train-intent --model embedding
..\.venv\Scripts\python.exe -m excel_assistant.cli evaluate-intent --model tfidf
..\.venv\Scripts\python.exe -m excel_assistant.cli calibrate-confidence
..\.venv\Scripts\python.exe -m excel_assistant.cli orchestrate "sum the sales column"
..\.venv\Scripts\python.exe -m excel_assistant.cli run .\book.xlsx "sum salary where region is West"
```

The same commands on macOS/Linux:

```bash
cd backend
../.venv/bin/python -m excel_assistant.cli doctor
../.venv/bin/python -m excel_assistant.cli version
../.venv/bin/python -m excel_assistant.cli schema "/path/to/workbook.xlsx"
../.venv/bin/python -m excel_assistant.cli train-intent --model tfidf
../.venv/bin/python -m excel_assistant.cli train-intent --model embedding
../.venv/bin/python -m excel_assistant.cli evaluate-intent --model tfidf
../.venv/bin/python -m excel_assistant.cli calibrate-confidence
../.venv/bin/python -m excel_assistant.cli orchestrate "sum the sales column"
../.venv/bin/python -m excel_assistant.cli run ./book.xlsx "sum salary where region is West"
```

`doctor` reports every capability (libraries, spaCy model, sentence-transformers
model cache, offline flag) **without importing heavy libraries or making
network requests**.

`schema` inspects a workbook and prints a JSON `WorkbookSchema`: worksheets,
columns, header paths, inferred types, samples, structured warnings and the
reliability flag. It is read-only and never saves the workbook.

```powershell
# Multi-row hierarchical header starting at row 2
..\.venv\Scripts\python.exe -m excel_assistant.cli schema .\book.xlsx `
  --header-start 2 --header-rows 2 --header-mode multi_row_hierarchical
```

`schema` accepts `--no-fill-forward` to disable merged-header propagation and
`--sample-limit` to change the number of retained sample values.

`train-intent` and `evaluate-intent` run only when invoked by an operator. Both
accept `--model tfidf|embedding`; training also accepts `--no-cv` and
`--no-persist`, and evaluation accepts `--no-persist`. They write joblib models
to `backend/models/` and JSON reports to `backend/reports/` (both git-ignored).
Artefacts record the dataset hash, configuration hash, seed and library
versions. No command downloads models.

## Natural language (Step 3)

The rules layer is deterministic and fully offline. It never deletes negation or
comparison cues, and it never invents a column for an incomplete filter.

```python
from excel_assistant.nlu import interpret_query

result = interpret_query(
    "show employees where department is IT excluding HR"
).result

result.intent       # Intent.FILTER_ROWS
result.conditions   # department eq "IT", department not_in ("HR",)
result.warnings     # ()
```

* `neq` is scalar inequality, `not_in` is membership exclusion, a negated
  `between` keeps leaf-level negation, and a negated compound becomes a negated
  `ConditionGroup`. The flat and grouped forms are mutually exclusive.
* A filter with no column (`employees in IT`, `staff without a manager`) keeps
  its value or field evidence plus a structured warning. The workbook-aware
  resolver chooses the column in a later step.
* Unsupported aggregates such as `median` return `Intent.UNKNOWN` plus an
  `unsupported-aggregate` warning; they are never mapped to an approved
  aggregate.
* Lookup and join are Phase 2 intents. Lookups support exact scalar `VLOOKUP`,
  `XLOOKUP` and `INDEX-MATCH`, including cross-sheet lookup sources. Joins
  support exact `INNER` and `LEFT` cross-sheet tables with explicit projections.
  Chart and pivot intents are recognised by the rules layer and admitted only at
  their configured phases (3 and 4 respectively); below those phases, or when
  required evidence is missing, they return structured unsupported or
  clarification responses instead of being silently substituted.

`interpret_query` remains rules-only in every step. Step 5 wraps its output with
a deterministic confidence decision; see below.

## Semantic model evaluation (Step 4)

Two offline intent classifiers are available behind `excel_assistant.training`:

* **TF-IDF + logistic regression** — combined word (1–2 gram) and `char_wb`
  character (3–5 gram) features, balanced classes, fixed seed. It needs no
  additional model files.
* **Sentence-transformer embeddings + logistic regression** — optional. The
  transformer is loaded from the local cache with `local_files_only=True` and
  is never pickled; only the linear classifier is persisted.

Training uses a committed JSONL dataset (`backend/data/intent_training.jsonl`,
450 labelled queries). A separate handcrafted, disjoint probe set
(`backend/data/intent_probe.jsonl`, 72 queries) measures paraphrase
generalisation. Reports include held-out accuracy, macro/weighted F1, per-class
precision/recall, confusion matrices, stratified 5-fold cross-validation and a
separate probe slice.

```python
from excel_assistant.training import train_tfidf_intent_model

outcome = train_tfidf_intent_model(persist=False)
outcome.report.accuracy      # deterministic held-out accuracy
outcome.report.probe         # handcrafted paraphrase metrics
```

Measured with seed 42:

| Model | Held-out accuracy | 5-fold CV accuracy | Probe accuracy |
|---|---|---|---|
| TF-IDF + LR | 91.1% | 92.2% ± 1.1% | 69.4% |
| Embedding + LR | 95.6% | 95.3% ± 2.3% | 79.2% |

The gap between held-out and probe scores is the template-overfitting gap; it
is reported rather than hidden. No model is wired into `interpret_query` in
Step 4. Rules remain first, and Step 5 owns confidence orchestration.

## Confidence orchestration (Step 5)

`excel_assistant.confidence` adds a deterministic, rules-first decision layer
around the unchanged Step 3 interpretation. The semantic model is **advisory**:
it is consulted only when rules leave the query unresolved, it never overrides
rules evidence, it never supplies a missing column/value/operator/aggregate, and
it never directly authorises execution.

```python
from excel_assistant.confidence import ConfidenceOrchestrator, orchestrate_query

decision = orchestrate_query("what columns are in the workbook")
decision.decision       # Decision.PROCEED
decision.band           # ConfidenceBand.HIGH
decision.source         # ConfidenceSource.RULES
decision.result         # original, unchanged NLUResult
decision.model_prediction  # None: the model was not consulted
```

Decision order:

1. **Absolute vetoes** — phase gating and Step 3 warnings such as
   `unsupported-aggregate`, `operation-negated` and unresolved filter fields.
2. **Rules resolution** — a clean rule at or above `intent_threshold` proceeds
   without consulting the model. Step 3 warnings and ambiguities survive.
3. **Advisory fallback** — a calibrated model proposal is banded as high /
   medium / low using `high_threshold`, `medium_threshold`, `reject_threshold`
   and `min_top_two_gap`. A high band produces a confirmation clarification,
   **never** automatic execution, because a familiar template is not proof of
   a safe operation.
4. **Conflict / unsupported** — disagreement between rules and the model yields
   the `CONFLICT` band and a clarification with the rules intent preserved;
   future-phase or `UNKNOWN` model proposals are rejected.

Raw logistic-regression probabilities are not treated as confidence. A single
temperature is fitted on the held-out split by grid-search negative
log-likelihood and verified on the disjoint probe set:

| Model | Temperature | Hold-out ECE raw → calibrated | Probe ECE raw → calibrated | High-band probe accuracy / coverage |
|---|---|---|---|---|
| TF-IDF + LR | 0.437 | 0.226 → 0.046 | 0.194 → 0.112 | 100.0% / 47.2% |
| Embedding + LR | 0.317 | 0.218 → 0.026 | 0.164 → 0.127 | 90.4% / 72.2% |

Probe calibration is worse than held-out calibration, and the embedding high
band is not perfect; both facts are why no semantic-only prediction may execute
without confirmation. The calibration bundle is generated offline:

```powershell
..\.venv\Scripts\python.exe -m excel_assistant.cli calibrate-confidence
```

It records model/dataset/config hashes, temperatures and full reliability
diagrams in `backend/models/intent_calibration.json` (git-ignored). Missing or
mismatched artefacts degrade to a rules-only clarification instead of loading
anything from the network. See [`docs/CHECKPOINT_E.md`](docs/CHECKPOINT_E.md).

## Operation planning (Step 6)

`excel_assistant.planning` converts an accepted, rules-origin decision plus
workbook metadata into a validated AST. It does not parse the user query again,
open a workbook, generate formula text or execute anything. A semantic-origin
decision, a clarification/rejection, a blocked Step 3 warning or an unsupported
future-phase intent cannot produce a plan.

```python
from excel_assistant.config import load_config
from excel_assistant.confidence import orchestrate_query
from excel_assistant.planning import plan_operation
from excel_assistant.schemas.planning import PlanStatus, validated_plan_from_outcome

decision = orchestrate_query("sum salary where region is West")
outcome = plan_operation(decision, workbook_schema, load_config())

if outcome.status is PlanStatus.PLANNED:
    validated = validated_plan_from_outcome(outcome)  # execution admission gate
    plan = validated.plan                             # immutable OperationPlan
    validated.plan_hash                               # deterministic AST hash
else:
    details = outcome.to_error_payload()
```

The planner resolves fields only from existing NLU entities and workbook
metadata. Ambiguous ties, low-confidence entities, missing filter values, missing
sort targets and missing formula-write targets are rejected. The independent
`validate_plan()` gate checks node order, reachability, role-scoped sheet
access, bounded A1 ranges, field/header identity, literal types, operator
compatibility, terminal nodes, phase scope and canonical shape; it never repairs
an invalid plan. It issues an opaque `ValidatedPlan`, and deserialization must
pass through the same
gate. Execution accepts only that token via `require_validated_plan()` plus
`require_validation_issued_plan()`; raw `OperationPlan` objects and unproven
tokens are rejected. See [`docs/CHECKPOINT_F.md`](docs/CHECKPOINT_F.md)
and [`docs/STEP6_READINESS_RE_AUDIT.md`](docs/STEP6_READINESS_RE_AUDIT.md).

## Execution (Step 7)

`excel_assistant.execution` turns a validated plan into a formula, an independent
pandas value, preflight reports and a safely written workbook. It never imports
`excel_assistant.nlu`, never re-reads the user query and has no raw-plan entry
point.

```python
from excel_assistant.config import load_config
from excel_assistant.execution import execute_validated_plan
from excel_assistant.schemas.planning import PlanStatus, validated_plan_from_outcome
from excel_assistant.workbook.source import open_workbook_source

config = load_config()
if outcome.status is PlanStatus.PLANNED:
    validated = validated_plan_from_outcome(outcome)
    with open_workbook_source("book.xlsx") as source:
        result = execute_validated_plan(validated, source, workbook_schema, config)

    result.formula          # FormulaSpec with explanation and function list
    result.value            # IndependentValue, engine="pandas-independent"
    result.recalc_state     # pending when a formula was written
    result.output_path      # book_assistant.xlsx by default
```

The default write policy is `copy_only`. `in_place_with_backup` creates a
timestamped backup before an atomic replace; `in_place` requires an explicit
policy override. Fidelity risks and uncached source formula cells are reported
before writing. See [`docs/CHECKPOINT_G.md`](docs/CHECKPOINT_G.md).

## End-to-end pipeline (Step 8)

`excel_assistant.pipeline.run_query()` joins the existing stages exactly once:
the Step 5 orchestrator interprets the query, the frozen Step 6 planner produces
a validated token, and the Step 7 executor writes a safe output. Every outcome
uses the shared `AssistantResponse` envelope; no HTTP endpoint is introduced.

```python
from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import ResponseStatus

response = run_query(
    "sum salary where region is West",
    "book.xlsx",
    session_id="request-1",
)

if response.status is ResponseStatus.OK:
    result = response.data["execution"]  # formula/value/table, audit
    validation = response.data["validation"]
    preflight = response.data["fidelity"], response.data["source_integrity"]
    response.model_dump(mode="json")  # every OK and error envelope is JSON-safe
```

`execution.table` carries actual `columns`, `rows` and `row_count` for filter,
sort and other table-producing queries; table results are also written to the
configured workbook table sheet. A generated formula that is not written reports
`formula_written=False` and `recalc_state=None`. Schema queries add
`data["columns"]` with real sheet, letter, key, header path, inferred type and
empty-header metadata, plus the full `data["workbook_schema"]`.

Clarifications, unsupported intents, planning rejections, execution failures
and typed workbook errors all return structured envelopes. The CLI exposes the
same facade as `run`; see [`docs/CHECKPOINT_H.md`](docs/CHECKPOINT_H.md).

## Streamlit frontend (Step 9)

`frontend/app.py` is a thin consumer of the same facade. It copies an uploaded
`.xlsx`/`.xlsm` workbook into a temporary workspace, sends one query through
`run_query()`, renders the shared `AssistantResponse` (values, tables, schema
metadata, formulas, clarifications, unsupported operations and typed errors),
and offers the generated workbook as a download. It does not import the NLU,
planning, validation or execution internals and writes no workbook itself.

Windows (PowerShell), from the repository root:

```powershell
.\.venv\Scripts\python.exe -m pip install -e ".\backend[ui]" --no-build-isolation
.\.venv\Scripts\python.exe -m streamlit run .\frontend\app.py
```

macOS/Linux:

```bash
.venv/bin/python -m pip install -e "./backend[ui]" --no-build-isolation
.venv/bin/python -m streamlit run ./frontend/app.py
```

The UI offers `copy_only` and `in_place_with_backup`; unconditional `in_place`
remains CLI/API-only. Because uploads are processed in a temporary workspace,
the local original file is never modified. See
[`docs/STEP9_STREAMLIT_FRONTEND.md`](docs/STEP9_STREAMLIT_FRONTEND.md) and
[`frontend/README.md`](frontend/README.md).

## Configuration

All values are configurable via environment variables:

| Variable | Default | Meaning |
|---|---|---|
| `EXCEL_ASSISTANT_PHASE` | `1` | Active capability phase (1–4) |
| `EXCEL_ASSISTANT_QUERY_MAX_CHARS` | `8192` | Maximum query length; longer input is a typed `QueryTooComplexError` |
| `EXCEL_ASSISTANT_QUERY_MAX_PARSE_DEPTH` | `250` | Maximum condition nesting; deeper input is a typed `QueryTooComplexError` |
| `EXCEL_ASSISTANT_INTENT_THRESHOLD` | `0.80` | Minimum intent confidence |
| `EXCEL_ASSISTANT_INTENT_GAP` | `0.10` | Minimum top-two probability gap |
| `EXCEL_ASSISTANT_RULE_SHORTCIRCUIT` | `0.95` | Rule layer short-circuit threshold |
| `EXCEL_ASSISTANT_ENTITY_THRESHOLD` | `0.85` | Minimum entity resolution confidence |
| `EXCEL_ASSISTANT_PLANNING_FUZZY_THRESHOLD` | `0.86` | Minimum header similarity for deterministic planning fallback |
| `EXCEL_ASSISTANT_PLANNING_MAX_CANDIDATES` | `5` | Maximum ambiguous candidates reported by planning |
| `EXCEL_ASSISTANT_WRITE_POLICY` | `copy_only` | `copy_only` / `in_place_with_backup` / `in_place` |
| `EXCEL_ASSISTANT_FORMULA_COMPAT` | `modern` | `modern` / `legacy` (MINIFS/MAXIFS fallbacks) |
| `EXCEL_ASSISTANT_SPACY_MODEL` | `en_core_web_sm` | Local spaCy pipeline |
| `EXCEL_ASSISTANT_ST_MODEL` | `sentence-transformers/all-MiniLM-L6-v2` | Local embedding model |
| `EXCEL_ASSISTANT_ST_DEVICE` | `cpu` | Inference device |
| `EXCEL_ASSISTANT_TRAINING_SEED` | `42` | Train/test split, CV and classifier seed |
| `EXCEL_ASSISTANT_TRAINING_TEST_SIZE` | `0.20` | Stratified held-out fraction |
| `EXCEL_ASSISTANT_TRAINING_CV_FOLDS` | `5` | Cross-validation folds |
| `EXCEL_ASSISTANT_SEMANTIC_ENABLED` | `true` | Allow the advisory semantic fallback |
| `EXCEL_ASSISTANT_SEMANTIC_MODEL` | `embedding` | Advisory model: `tfidf` / `embedding` |
| `EXCEL_ASSISTANT_CONFIDENCE_HIGH` | `0.90` | Calibrated high band minimum |
| `EXCEL_ASSISTANT_CONFIDENCE_MEDIUM` | `0.70` | Calibrated medium band minimum |
| `EXCEL_ASSISTANT_CONFIDENCE_REJECT` | `0.40` | Reject below this calibrated score |
| `EXCEL_ASSISTANT_CONFIDENCE_GAP` | `0.30` | Minimum top-two gap for the high band |

## Roadmap

| Phase | Capabilities |
|---|---|
| **1** | SUM, AVERAGE, COUNT, MIN, MAX, `*IFS` formulas, conditional filtering, comparisons, sorting, safe formula writing, multi-step aggregations, validation |
| **2** | VLOOKUP, XLOOKUP, INDEX-MATCH, cross-sheet lookups and joins |
| **3** | Chart generation and formatting |
| **4** | Static summary-table pivots with a versioned `PivotRecipe` (complete; native PivotTables remain out of scope) |
| **9** | Streamlit frontend |

Phase 2 was delivered in checkpoints. Checkpoint A implements exact scalar
single-sheet and cross-sheet lookups. Checkpoint B adds exact cross-sheet joins:
`INNER` and `LEFT` only, explicit projected aliases, unique right-side keys,
preserved left-row order and evaluator-emitted tables. Joins remain phase-gated
and produce no Excel formula; they reuse the table writer.

Phase 3 provides deterministic static `BAR`, `COLUMN`, `LINE`, `PIE`,
`DOUGHNUT` and `AREA` charts from cached cell values, written only by the safe
writer to a configurable helper sheet. `PIE` and `DOUGHNUT` use one value
series; `AREA` supports multiple. Charts require phase 3, are never converted
to formulas, and expose matching placement metadata in `ExecutionResult.chart`.
A generated helper is identified by its provenance property, in-sheet marker
and header row; a user worksheet with the same name is never deleted. Scatter
and bubble charts remain unsupported and are clarified without substitution.
Combo charts, secondary axes and chart sheets remain out of scope.

Phase 4 provides deterministic static pivot summaries from cached worksheet
values. It supports `SUM`, `COUNT`, `AVERAGE`, `MIN` and `MAX`, row and column
grouping, validated filters and configurable totals. A generated summary is
written to a configurable helper sheet with provenance and paired with a
versioned `PivotRecipe` sidecar recording source, plan and data hashes. Pivots
require phase 4, never generate Excel formulas or request recalculation, and
are capped by the configured `phase.pivot_cell_cap` (default 50,000 summary
cells). Native PivotTables, slicers, timelines, refresh and `RECIPE_ONLY` output
remain unsupported.

## Guarantees and limits

* No network access during normal queries: offline environment defaults are
  installed before any ML import, models are loaded from local caches only, and
  an integration test runs the complete pipeline with socket entry points
  blocked.
* The Streamlit frontend is a thin consumer: every submission calls
  `run_query()` once, uploaded bytes live in a temporary workspace, and the
  UI exposes no second interpretation, planning, validation or execution path.
* Missing models degrade to the rule/TF-IDF path; recall decreases, precision
  does not.
* The original workbook is never overwritten by default; the user chooses a
  copy or an in-place write with backup.
* Planning is read-only and offline. Only a rules-origin `PROCEED` decision can
  become an AST; execution accepts only the `ValidatedPlan` issued by the
  independent validator. Validation and deserialization recompute the plan id
  from AST content and reject a forged identifier.
* Query length and parse depth are bounded. Overlong or pathologically nested
  queries produce typed rejections rather than leaking `RecursionError`.
* Filter, sort and schema queries return the actual matching rows, ordered rows
  or column metadata in the response; success status alone is not the result.
  Missing or non-finite table cells are serialized as JSON `null`, never as
  `NaN`, `Infinity` or `"NaT"`.
* Schema extraction is read-only. It accepts `.xlsx`/`.xlsm`, hashes the bytes
  for stable identity, and rejects `.xls`, encrypted and corrupt files with
  typed errors.
* Header resolution preserves single-row, multi-row and merged headers. Empty
  and duplicate headers remain distinct candidates; a column is identified by
  sheet and letter, never by textual position.
* Uncached formula values and Excel error values are reported as unknown, never
  coerced to zero or text. Criteria masks treat Excel error cells as non-matches
  in both the generated formula and the independent evaluator.
* `openpyxl` does not calculate formulas; reported values come from an
  independent pandas computation and are labelled as such.
* Formatting fidelity is bounded by `openpyxl`; see
  [`docs/FIDELITY_LIMITATIONS.md`](docs/FIDELITY_LIMITATIONS.md).
* Phase 4 summaries are independent cached-value computations, not native
  PivotTables. Every accepted pivot plan passes a grand-total cross-check and
  stays within the configured summary-cell cap; the writer pairs the helper
  sheet with a versioned `PivotRecipe` under a cooperative advisory lock.

See [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md),
[`docs/DECISIONS.md`](docs/DECISIONS.md) and
[`docs/PHASE4_STATIC_PIVOTS.md`](docs/PHASE4_STATIC_PIVOTS.md) for the full
design record.
