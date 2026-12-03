# Phase 4 — Static pivot summaries

**Status.** Complete and shipped. Phase 4 was committed as
`f48bfa500769206f69c45fa098caf508c894ee9f` (`Complete Phase 4 static pivot
support`) with the follow-up whitespace correction
`d19c96145ae510b3976199c482c2c827a228d573`. This record closes the Phase 4
documentation gap left by that commit.

---

## 1. Scope

Phase 4 turns a natural-language pivot request into a deterministic static
summary table computed by the independent pandas evaluator and written by the
safe writer. It does **not** create a native Excel PivotTable, pivot cache,
slicer, timeline or refreshable object.

| Supported | Explicitly unsupported |
|---|---|
| `SUM`, `COUNT`, `AVERAGE`, `MIN`, `MAX` | Native PivotTables, pivot caches and refresh |
| One or more row grouping fields | `RECIPE_ONLY` output |
| Optional one or more column grouping fields | Slicers, timelines and pivot formulas |
| Validated filters and configurable row/column/grand totals | Backend Excel recalculation |
| `SUMMARY_TABLE` output plus versioned `PivotRecipe` v1 | Cross-sheet pivot fields and aggregate-referencing filters |

The configured phase remains `1` by default; `EXCEL_ASSISTANT_PHASE=4` is
required before a pivot request can pass the orchestration and validation gates.
`current_phase` is bounded to `1..4`.

---

## 2. User-facing behavior

`nlu/rules.py` recognises explicit pivot and `group by` wording and calls the
pure evidence parser in `nlu/pivots.py`. That parser only emits unresolved
`PivotSpec` evidence; it never opens a workbook, resolves a column or chooses a
plan. Missing or conflicting fields, unsupported aggregates and unsupported
output modes are withheld with stable warnings.

The confidence layer admits a pivot only when rows, values and an explicit
supported aggregate are present. Otherwise `run_query()` returns the shared
`AssistantResponse` envelope as a structured clarification or unsupported
response. An integration test asserts that `recipe-only` output is unsupported
and that a pivot without a row field is a clarification, rather than a silent
substitution.

On success, `data["execution"]["pivot"]` carries a `PivotArtifact` with helper
sheet name, anchor, counts, recipe path and hashes. The response envelope is
JSON-safe through `model_dump(mode="json")`.

---

## 3. Planning and validation

`planning/planner.py` emits the canonical terminal shape `Scan -> Pivot`.
`planning/validation.py` admits it only when all of the following hold:

* exactly one pivot node and one scan node, with the pivot terminal;
* configured phase is at least 4;
* output mode is `SUMMARY_TABLE`; `RECIPE_ONLY` is rejected;
* at least one row field and one value field are present;
* every row, column, value and filter field resolves to the scanned worksheet;
* structural roles are unique, value aggregates are not repeated, and explicit
  value aliases are case-insensitively unique;
* aggregates are limited to `SUM`, `COUNT`, `AVERAGE`, `MIN` and `MAX`;
* non-`COUNT` aggregates target numeric columns;
* pivot filters do not reference another node's aggregate.

`PivotNode` is part of the discriminated Phase 1–4 AST vocabulary and remains
subject to the same frozen `ValidatedPlan` hand-off as every other operation.
No raw plan, dictionary or look-alike can reach execution.

---

## 4. Evaluation semantics

`execution/evaluator.py` computes `PivotData` from cached worksheet values only.
It does not read generated formula text and does not ask Excel to calculate.

* Group keys preserve type: blanks, missing values, Excel errors, booleans,
  dates, finite decimals, numbers and strings remain distinct. Non-finite
  grouping values are rejected with a typed pivot error.
* Detail groups are emitted in first-seen row order; multiple row and column
  fields preserve nested order and optional subtotals.
* Filters are applied through the existing validated condition masks before
  grouping.
* Aggregates reuse Phase 1 `_aggregate_series()` semantics: `COUNT` counts
  numeric values, errors propagate instead of becoming zero, blanks stay
  unknown, and non-finite aggregate results are rejected.
* Row and column totals are configurable; a grand-total cross-check always
  verifies that detail groups partition the same raw rows used for totals,
  even when grand totals are omitted from the displayed table.
* Required output cells are counted as `column_count + row_count *
  column_count`. Exceeding `phase.pivot_cell_cap` (default 50,000) raises a
  typed `pivot-cell-cap-exceeded` error before the summary is returned.
* `PivotData.content_hash` is a deterministic canonical digest of fields,
  filters, totals, headers and cells, excluding placement provenance.

---

## 5. Artifacts and write safety

The executor builds a `PivotRecipe` v1 from the evaluated summary and the
validated plan:

* `source_hash` — hash of the source workbook;
* `plan_hash` — hash of the validated AST;
* `data_hash` — `PivotData.content_hash`;
* row, column and value roles, filters, totals, output mode and cell count;
* `recipe_hash` — canonical digest of the recipe payload.

`PivotArtifact` adds the configured sheet name and A1 anchor, rectangular row,
column and cell counts, the resolved sidecar path and `artifact_hash`. The
writer writes the summary to a generated helper sheet identified by a workbook
custom property, an in-sheet marker and a header check. A genuine user worksheet
with the configured helper name is preserved and the write fails safely.

The recipe is a deterministic JSON sidecar at the configured
`write.pivot_recipe_suffix` (default `.pivot.json`) beside the output workbook.
For a pivot write the writer:

* holds a cooperative advisory lock for the output/recipe pair;
* recovers or quarantines interrupted commits using a journal and hash-backed
  transaction record;
* rechecks source identity on open and before replacement when the caller
  supplies expected hash/id values;
* rolls back the workbook when the sidecar replace fails;
* never requests recalculation and emits no formula for a pivot plan.

The lock, journal and hash checks protect cooperative writers and interrupted
commits. They do not provide filesystem-level two-file atomicity, protection
against non-cooperative processes or power-loss durability; see
[`FIDELITY_LIMITATIONS.md`](FIDELITY_LIMITATIONS.md).

---

## 6. Integration points

| Area | Files |
|---|---|
| Rules evidence | `backend/excel_assistant/nlu/rules.py`, `nlu/pivots.py`, `schemas/nlu.py` |
| Safety decision | `confidence/orchestrator.py`, `confidence/responses.py`, `schemas/api.py` |
| Validated AST | `schemas/plan.py`, `planning/planner.py`, `planning/validation.py` |
| Independent computation | `execution/evaluator.py`, `execution/executor.py`, `schemas/execution.py` |
| Durable artifacts | `execution/writer.py`, `config.py`, `workbook/source.py` |
| One facade | `pipeline.py`; the Streamlit frontend consumes only its response envelope |

No Phase 4 path adds a second parser, second execution facade, network call or
LLM call.

---

## 7. Edge cases verified

| Edge case | Expected behavior |
|---|---|
| Pivot requested below phase 4 | Structured `unsupported`; no workbook opened by the facade |
| `recipe-only` or other output mode | Unsupported response from orchestration; rejected again in validator, PivotData and executor |
| Missing row/value/aggregate evidence | Stable warning and clarification, never invented fields |
| Repeated field roles or duplicate aliases | Planning/validation rejection with ambiguity details |
| Non-numeric non-`COUNT` value field | `INVALID_FIELD_TYPE` rejection |
| Blank, error and missing group values | Distinct typed labels; errors are not coerced to zero |
| Non-finite grouping or aggregate value | Typed pivot execution error |
| Empty column group combinations | Explicit empty combination column, not an invented row |
| Output above the cell cap | `pivot-cell-cap-exceeded` before materialisation |
| Totals disabled | Display omits totals; cross-check still runs |
| Existing user worksheet at helper name | Write fails without deleting or replacing it |
| Forged, stale or orphan sidecar | Rejected, recovered or quarantined under hash-backed rules |
| Interrupted workbook/sidecar commit | Journal recovery on the next write; rollback when restoration is impossible |
| Concurrent cooperative pivot writers | Advisory lock produces `WorkbookLockedError` |
| Later source edits | Summary is a snapshot and does not refresh |

---

## 8. Verification evidence

Phase 4 added 91 `def test_` functions across five pivot-specific files:

| File | Test functions |
|---|---:|
| `backend/tests/unit/test_nlu_pivots.py` | 16 |
| `backend/tests/unit/test_phase4_pivots.py` | 27 |
| `backend/tests/unit/test_execution_pivot_executor.py` | 2 |
| `backend/tests/unit/test_execution_pivot_writer.py` | 40 |
| `backend/tests/integration/test_phase4c_pivot_end_to_end.py` | 6 |

The integration file has seven collected cases because one function is
parameterized. After the follow-up correction, its targeted run was `7 passed`.
At the verified baseline used for this record, the complete suite was
`1378 passed, 3 skipped in 260.69s (0:04:20)` with exit code 0. The final Phase
5A documentation and typing rerun reproduced `1378 passed, 3 skipped in
137.54s (0:02:17)` with exit code 0.

---

## 9. Compatibility and limitations

Phase 4 leaves Phase 1 formulas/aggregations, Phase 2 exact lookups/joins and
Phase 3 static charts on their existing paths. Protected contracts, dependency
metadata and the Step 8.1 hardening document are unchanged. The semantic model
remains advisory and cannot unlock a phase.

Static summaries reflect cached source values at execution time. They do not
follow later edits, do not preserve or create native PivotTable objects, and
cannot represent every Excel pivot feature. Formatting fidelity remains bounded
by `openpyxl`. Native PivotTables, slicers, timelines, pivot formulas, refresh
and network/LLM operation remain out of scope.
