# Checkpoint H — End-to-end and performance

**Date:** 2026-11-23

**Scope:** Step 8 only. Steps 0–7 remain frozen/approved. Step 9 (Streamlit UI)
was not started.

**Status:** complete and approved.

> **Post-approval note.** The verification figures below are the historical Step
> 8 approval evidence. Subsequent Step 8.1 hardening fixed response-contract and
> reliability defects without changing the approved stage boundaries; see
> [`STEP8_1_HARDENING.md`](STEP8_1_HARDENING.md). The current full suite is
> recorded there.

## Verdict

**READY FOR APPROVAL.**

A fresh independent read-only audit found no blocking implementation, boundary,
safety, offline, performance or test failures. Step 8 is a thin real facade over
the frozen stages, and all Step 7 protections remain intact.

---

## 1. What was added

| File | Purpose |
|---|---|
| `backend/excel_assistant/pipeline.py` | `run_query()`: one confidence orchestration pass, deterministic planning, validated-plan admission and Step 7 execution, returning `AssistantResponse`. |
| `backend/excel_assistant/cli.py` | `run` command: JSON adapter over `run_query()` with workbook/header/session/write-policy options. |
| `backend/tests/integration/test_pipeline_flow.py` | Real-workbook happy path, short-circuits, planning rejection, typed errors, stale-workbook mutation, single interpretation and determinism. |
| `backend/tests/integration/test_pipeline_offline.py` | Fresh-process socket-blocked end-to-end offline test. |
| `backend/tests/unit/test_cli_run.py` | CLI success, unsupported, invalid parameter and parser coverage. |
| `backend/tests/performance/test_pipeline_performance.py` | 5,000-row end-to-end budget test. |
| `backend/tests/architecture/test_step8_pipeline_boundaries.py` | Real-facade, validated-hand-off, no-direct-NLU, no-HTTP and single-pipeline guards. |

The earlier `test_package_contains_no_placeholder_pipeline` guard was
deliberately replaced by Step 8 with a guard that requires a real facade using
the actual stage entry points. This is recorded in DECISIONS D-055.

---

## 2. Acceptance evidence

| Requirement | Result | Evidence |
|---|---|---|
| One interpretation path | **Pass** | `run_query()` calls `orchestrate_query()` exactly once per call; a counting test asserts one call per invocation. |
| Frozen Step 6 planner | **Pass** | The facade passes the original `ConfidenceDecision` to `plan_operation()` and never builds or repairs an AST. |
| Validated Step 7 hand-off | **Pass** | Only `validated_plan_from_outcome()` is admitted; `execute_validated_plan_detailed()` re-applies the Step 7 provenance gate. No `ValidatedPlan.issue()` or private proof use. |
| Uniform API envelope | **Pass** | OK, clarification, unsupported, planning-rejected, execution-failed and typed-error paths all return `AssistantResponse`. |
| Full execution transparency | **Pass** | `data` includes plan id/hash, workbook hash, execution result, validation report, fidelity report and source-integrity report. |
| CLI without web surface | **Pass** | `python -m excel_assistant.cli run <workbook> <query>` prints JSON; architecture guard forbids FastAPI/Flask/uvicorn/starlette/requests/httpx/aiohttp imports. |
| Step 7 protections preserved | **Pass** | Stale-workbook mutation after planning is rejected end-to-end with `stale_workbook`; Step 7 suites remain green. |
| Offline by construction | **Pass** | Complete pipeline runs in a fresh process with `socket.socket`, `create_connection`, `getaddrinfo` and `gethostbyname` replaced by a raising stub. |
| Performance | **Pass** | 5,000-row end-to-end query completes within the 30s budget; locally measured 1.93s. |

---

## 3. Verification

```text
Targeted Step 8 suite:         18 passed in 3.85s
Full backend suite:           755 passed in 25.92s
Failures:                       0
Skipped:                        0
5,000-row pipeline smoke:       1.47s in the audit run (budget 30s)
```

Commands:

```powershell
$env:PYTHONIOENCODING='utf-8'; ..\.venv\Scripts\python.exe -B -m pytest -q -p no:cacheprovider -o addopts="" tests/integration/test_pipeline_flow.py tests/integration/test_pipeline_offline.py tests/unit/test_cli_run.py tests/architecture/test_step8_pipeline_boundaries.py tests/performance/test_pipeline_performance.py

$env:PYTHONIOENCODING='utf-8'; ..\.venv\Scripts\python.exe -B -m pytest -q -p no:cacheprovider -o addopts=""
```

The full suite includes all Step 0–7 tests and all architecture guards. No Step
0–7 implementation file was weakened. No Step 9 module, HTTP endpoint or
`pipeline.py` outside the public package module was added.

The independent audit also confirmed the suite grew by exactly 18 tests from the
Step 7 baseline of 737.

---

## 4. Independent audit dispositions

The audit reported no blocking findings. Its non-blocking observations were
resolved as follows:

* **Status documentation before the verdict.** The audit correctly noted that
  draft `README.md` and `ARCHITECTURE.md` wording used "approved" before the
  verdict was published. The clean verdict is now recorded here, so the final
  approved wording is accurate.
* **Checkpoint provenance.** This checkpoint file was written intentionally by
  the implementing assistant before the verdict as a draft, then finalized here.
* **Offline test scope.** The socket-blocked test disables the optional semantic
  fallback so the rules-resolved end-to-end path is deterministic. Local-only
  model loading, offline environment defaults and lazy imports remain covered by
  the frozen Step 4/5 guards; no query path performs a download.
* **Unsupported envelope.** The unsupported response is the unchanged frozen
  Step 5 envelope. It validates the shared-response contract; adding band/source
  data to that specific branch would modify a frozen layer and was not required.
* **Architecture wording.** The package reference was corrected to the actual
  `pipeline.py` module.

---

## 5. Known limits

* The CLI is the only command adapter; there is deliberately no HTTP execute
  endpoint and no Streamlit UI in Step 8.
* Detailed reports are exposed as JSON-compatible dictionaries in
  `AssistantResponse.data`; a future typed frontend contract can wrap them
  without changing this facade.
* The performance budget is intentionally generous. It detects gross
  regressions, not small machine-to-machine timing differences; the measured
  margin is roughly 20x.
* The optional semantic model remains advisory. Rules-resolved queries never
  load it, and missing artefacts degrade to rules-only behaviour.
