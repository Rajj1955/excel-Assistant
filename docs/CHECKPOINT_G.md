# Checkpoint G — Step 7 Execution

## Status

**Complete and approved.** Step 7 turns the Step 6 `ValidatedPlan` hand-off into
a formula, an independent value, read-only preflight reports and a safely written
workbook. The original readiness blockers were remediated and verified by a
fresh independent audit. Steps 0–6 remain unchanged. No `pipeline.py`, CLI
execution command or HTTP endpoint was added at this checkpoint; Step 8 began
only after approval and is recorded in [`CHECKPOINT_H.md`](CHECKPOINT_H.md).

---

## Scope

| Area | Step 7 implementation |
|---|---|
| Admission | `require_validated_plan()` / `validated_plan_from_outcome()` plus `require_validation_issued_plan()` at every public plan entry point |
| Formula | `excel_assistant/formula/generator.py`: AST → Excel formula, explanation, function list, compatibility profile and lint |
| Evaluation | `excel_assistant/execution/evaluator.py`: pandas evaluation of the same AST, NaN/error provenance |
| Preflight | `excel_assistant/execution/preflight.py`: ZIP-part fidelity scan and uncached source-formula scan |
| Write safety | `excel_assistant/execution/writer.py`: copy-only default, timestamped backup, atomic replace, recalculation flag, text escaping |
| Orchestration | `excel_assistant/execution/executor.py`: immutable `ExecutionResult` plus detailed reports |
| Tests | unit, integration-style workbook tests and architecture guards |

---

## Execution flow

```text
ValidatedPlan
  → type + provenance admission gates
  → workbook/schema/config identity check
  → read-only fidelity + source-integrity preflight
  → pandas evaluation of the same AST
  → formula generation and lint
  → validation report (tolerance + provenance)
  → safe workbook write
  → ExecutionResult + AuditEntry
```

Execution never imports `excel_assistant.nlu`, never reads the original query to
make a decision and never accepts a raw `OperationPlan`, dictionary or structural
look-alike. Query text is copied into the audit record as provenance only.

---

## Formula generation

* Emits Phase 1 aggregates with the approved functions `SUM`, `AVERAGE`, `COUNT`,
  `MIN` and `MAX`.
* Applies `ScanNode.cell_range` before column references and quotes sheet names
  safely.
* Supports scalar and membership comparisons, bounded ranges, nested `AND`/`OR`
  groups and earlier-aggregate references.
* Uses the bundled 140+ function registry for known-function and arity checks.
* Honours `FormulaConfig.compatibility`; modern-only functions are rejected for
  a legacy profile with an explicit formula-compatibility reason.
* Recording the compatibility profile in `FormulaSpec.explanation` satisfies
  D-012.

---

## Independent evaluation and validation

* The evaluator reads only the cached-value view for data and keeps uncached
  source formulas as unknown values, never zero.
* `IndependentValue` distinguishes numbers, `NaN` and Excel-style errors and is
  always tagged `engine = "pandas-independent"`.
* `ValidationReport` pairs a linted formula with the independent value, records
  the configured `rtol`/`atol`, and reports pending Excel recalculation.
* An optional expected value can be supplied for a numeric tolerance
  cross-check; a mismatch returns a typed `FAILED` result without writing.
* The backend never claims that Excel calculated the reported value.

---

## Write safety

* `WritePolicy.COPY_ONLY` is the default and writes `<name>_assistant.xlsx`.
* `IN_PLACE_WITH_BACKUP` creates a timestamped backup before replacing the
  source through a temporary file and `os.replace`.
* `IN_PLACE` requires an explicit policy override.
* Locked files raise `WorkbookLockedError`; `.xls`, encrypted and corrupt files
  keep their Step 0–6 typed rejections.
* `.xlsm` output is written with `keep_vba=True` and an `.xlsm` extension.
* `workbook.calculation.fullCalcOnLoad` is set explicitly.
* Text beginning with `=`, `+`, `-`, `@`, tab or carriage return is stored as
  text. Control characters are stripped and recorded in warnings.
* An `AuditEntry` and the row written to `Assistant Results` carry query, plan
  id, AST hash, paths, policy, formula, independent value and warnings.

---

## Implementation map

| File | Responsibility |
|---|---|
| `backend/excel_assistant/formula/generator.py` | Formula emission and lint |
| `backend/excel_assistant/formula/__init__.py` | Public formula exports |
| `backend/excel_assistant/execution/evaluator.py` | pandas evaluation |
| `backend/excel_assistant/execution/preflight.py` | Fidelity and integrity scans |
| `backend/excel_assistant/execution/writer.py` | Safe workbook mutation |
| `backend/excel_assistant/execution/executor.py` | Validated-plan orchestration |
| `backend/excel_assistant/execution/__init__.py` | Public execution exports |
| `backend/tests/unit/test_formula_generation.py` | Formula and lint tests |
| `backend/tests/unit/test_execution_evaluator.py` | Evaluation tests |
| `backend/tests/unit/test_execution_preflight.py` | Preflight tests |
| `backend/tests/unit/test_execution_writer.py` | Write-policy tests |
| `backend/tests/unit/test_execution_executor.py` | Orchestration tests |
| `backend/tests/architecture/test_execution_step7_boundaries.py` | Step 7 boundary guards |

---

## Known limitations

* Only Phase 1 AST nodes are executable. `LOOKUP`, `JOIN`, `CHART` and `PIVOT`
  remain phase-gated.
* Excel-side results are not available in the backend. Values are independent
  pandas results and `recalc_state` remains pending until Excel opens the file.
* Fidelity findings are informational; `openpyxl` still bounds what survives a
  load/save cycle.
* There is no CLI or HTTP execution surface in Step 7. The library API is the
  intended integration point for a later checkpoint.

---

## Verification

* Step 7 tests collected: **143**.
* Targeted Step 7 + boundary suite after remediation: **152 passed**.
* Full backend suite after remediation: **737 passed**, 0 failures (baseline was
  594 before Step 7 and 700 before blocker remediation).
* Fresh independent re-audit verdict: **READY FOR APPROVAL**; see
  [`STEP7_READINESS_RE_AUDIT.md`](STEP7_READINESS_RE_AUDIT.md).
* Gates run: formula generation, function registry, evaluator, preflight,
  writer, executor, Step 7 architecture guards, planning/execution boundary and
  import guards, followed by the full suite.

No Step 0–6 implementation file was changed and no Step 0–6 test was removed or
weakened.
