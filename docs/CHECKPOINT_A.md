# Checkpoint A — Contracts and AST vocabulary

**Scope.** Step 0 (environment, skeleton, offline bootstrap, test configuration,
documentation) and Step 1 (typed contracts, configuration, error hierarchy,
function registry, disabled LLM provider, capability/model interfaces).

**Status.** Complete. No workbook, NLU, planning, execution, dialogue or UI
business logic is implemented in this checkpoint.

---

## Acceptance criteria

| # | Criterion | Status | Evidence |
|---|---|---|---|
| A1 | Every contract round-trips through JSON | **Pass** | `tests/unit/test_contract_round_trip.py` |
| A2 | Full Phase 1–4 AST vocabulary with phase gating and structured `UnsupportedOperationError` | **Pass** | `schemas/plan.py`, `tests/unit/test_schemas_plan.py` |
| A3 | Five-dimension `ConfidenceReport`; no hard-coded thresholds | **Pass** | `schemas/nlu.py`, `config.py`, `tests/unit/test_config.py` |
| A4 | `HeaderConfig` supports 1..N rows (1-based) and records audit flags | **Pass** | `schemas/workbook.py`, `tests/unit/test_schemas_workbook.py` |
| A5 | `WorkbookSchema` carries warnings and a reliability flag | **Pass** | `schemas/workbook.py`, `tests/unit/test_schemas_workbook.py` |
| A6 | Phase-partitioned `Intent` (incl. `filter_rows`) and three `NegationScope` values, with multi-condition and sort evidence | **Pass** | `schemas/nlu.py`, `tests/unit/test_schemas_nlu.py` |
| A7 | Exact HITL payload snapshot | **Pass** | `schemas/dialogue.py`, `schemas/api.py`, `tests/unit/test_schemas_dialogue.py` |
| A8 | `DisabledLLMProvider` raises and imports no client | **Pass** | `llm/base.py`, `tests/unit/test_llm_stub.py`, architecture import test |
| A9 | Bundled Excel function registry loads and validates | **Pass** | `formula/functions.py`, `data/excel_functions.json`, `tests/unit/test_functions_registry.py` |
| A10 | Executable architecture and offline guards | **Pass** | `tests/architecture/test_import_guards.py` |
| A11 | Documentation populated | **Pass** | `README.md`, `docs/ARCHITECTURE.md`, `docs/DECISIONS.md`, `docs/FIDELITY_LIMITATIONS.md` |
| A12 | No business logic in Step 1 | **Pass** | `workbook/`, `nlu/`, `planning/`, `execution/`, `dialogue/`, `training/` contain package docstrings only |

Test suite: **99 tests** at the initial contract checkpoint, **109 tests** after
the approved safeguard additions (negation canonicalization, filter trees,
header-range bounds), including light-import and offline-environment subprocess
guards. Step 2 later increased the suite to 146 tests; see
[`CHECKPOINT_B.md`](CHECKPOINT_B.md).

---

## Deliberate constraints recorded at this checkpoint

* `ExecutionResult.recalc_state` is `pending` only when a formula is present;
  a pure independently computed value reports no recalculation state.
  The backend never claims Excel calculated a value.
* `schema_version = 1` on `WorkbookSchema` and `OperationPlan`; any breaking
  contract change increments it.
* `Intent` values for future phases (`lookup`, `create_chart`,
  `pivot_summary`) exist but are gated by `PhaseConfig`.
* `MEDIAN` is **not** offered: it is outside the approved Phase 1 aggregate
  list. Enabling it requires an explicit capability change.
* Fuzzy header matching may use `rapidfuzz` if present, but correctness cannot
  depend on it.

## Setup provisioning performed

```
python -m venv .venv --system-site-packages
.venv\Scripts\python.exe -m pip install -e backend --no-build-isolation
.venv\Scripts\python.exe -m pip install "spacy>=3.8,<4" "sentence-transformers>=3.0,<6" "rapidfuzz>=3.9"
.venv\Scripts\python.exe -m spacy download en_core_web_sm
```

Then pre-fetch the sentence-transformers model once (see README).

Model provisioning is setup-only. Application imports install
`HF_HUB_OFFLINE=1`, `TRANSFORMERS_OFFLINE=1`, `HF_HUB_DISABLE_TELEMETRY=1` and
`HF_HUB_DISABLE_IMPLICIT_TOKEN=1` before any ML import, and sentence
transformers load with `local_files_only=True`.
