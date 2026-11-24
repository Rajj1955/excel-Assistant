# Step 6.1 — Targeted Aggregate + Sort Plan-Shape Hardening

**Scope:** a narrow Step 6 planning correction, Step 6/8 regression coverage and
this remediation record. Steps 0–5 were not changed. Step 7 production logic was
not changed. Step 8 production logic was not changed. Step 9 was not started.

**Baseline:** Step 8.1 completion at `678b20f`, with 773 passing tests and the
Step 8.1 audit record preserved separately.

---

## 1. Original defect and root cause

The query `sum salary sorted by region` was interpreted as:

```text
Intent.AGGREGATE + resolved SortSpec(region, ascending)
```

The planner then built this AST:

```text
ScanNode -> AggregateNode -> SortNode -> EmitNode(kind=VALUE, source_node="sort1")
```

The validator checked only that `emit1` referenced an earlier node. It did not
check whether that source could produce the result kind required by
`EmitKind.VALUE`. The plan was therefore issued as a `ValidatedPlan`.

The independent evaluator stores a frame for every `SortNode`:

```python
state.frames[node.id] = _sort_frame(state, node, current)
```

Only an aggregate stores a scalar:

```python
state.node_values[node.id] = _aggregate(state, node, current)
```

Consequently, the `VALUE` emit called `_scalar_for("emit1", "sort1")`, which
raised:

```text
node 'emit1' references 'sort1', which has no scalar result
```

The public response was `execution_failed`, even though the query was
recognisable and the failure was a plan-shape error that should have been
rejected during planning.

**Root cause:** the planner allowed sorting after an aggregate, and the
validator had no source-capability contract for emit nodes.

---

## 2. Implementation

### 2.1 Planner rejection

`backend/excel_assistant/planning/planner.py` now rejects an aggregate plan when
sort resolution would actually append a `SortNode`:

```python
if sort_keys:
    if intent is Intent.AGGREGATE:
        raise planning_error(
            PlanRejectionReason.INVALID_PLAN,
            "an aggregate result is a scalar, not a table; sorting an "
            "aggregate result is not supported",
            intent=intent.value,
            sort_key_count=len(sort_keys),
        )
    nodes.append(SortNode(id="sort1", keys=sort_keys, limit=sort_limit))
```

The guard is deliberately based on `sort_keys`, not on the presence of sort
evidence. Direction-only or unresolved sort evidence still fails earlier in
`_sort_keys()` with its existing typed rejection, and no `SortNode` is created.

### 2.2 Validator source-kind contract

`backend/excel_assistant/planning/validation.py` now mirrors the evaluator's
actual storage capabilities:

```python
_TABLE_SOURCE_TYPES = (ScanNode, FilterNode, AggregateNode, SortNode)
_SCALAR_SOURCE_TYPES = (AggregateNode,)
_EMIT_SOURCE_TYPES = {
    EmitKind.VALUE: _SCALAR_SOURCE_TYPES,
    EmitKind.TABLE: _TABLE_SOURCE_TYPES,
    EmitKind.FORMULA: _SCALAR_SOURCE_TYPES,
}
```

An emit node is rejected when its effective source (explicit `source_node` or
the previous node) cannot produce the requested result kind. The check happens
before a `ValidatedPlan` is issued. `deserialize_plan()` already calls
`validate_plan()`, so deserialized plans inherit the same protection.

The contract preserves all supported Phase 1 shapes:

* `AggregateNode -> EmitNode(VALUE)` remains valid;
* `ScanNode/FilterNode/AggregateNode/SortNode -> EmitNode(TABLE)` remains valid;
* `AggregateNode -> EmitNode(FORMULA) -> WriteNode(FORMULA)` remains valid;
* a table-producing node cannot feed a `VALUE` or `FORMULA` emit.

### 2.3 Error behaviour

The invalid aggregate-plus-sort query now returns through the existing planning
error envelope:

```text
response.status:        error
response.error.code:    planning_rejected
data["plan_status"]:    rejected
data["plan_rejection"]: invalid-plan
data["plan_reasons"]:   invalid-plan: an aggregate result is a scalar, ...
```

There is no `data["execution"]`, no output workbook is created, and the source
workbook is unchanged.

---

## 3. Files changed

Production code:

* `backend/excel_assistant/planning/planner.py`
* `backend/excel_assistant/planning/validation.py`

Tests:

* `backend/tests/unit/test_planning_planner.py`
* `backend/tests/unit/test_planning_validation.py`
* `backend/tests/unit/test_planning_validation_edges.py`
* `backend/tests/unit/test_planning_hardening.py`
* `backend/tests/integration/test_pipeline_flow.py`
* `backend/tests/architecture/test_planning_execution_boundary.py`

Documentation:

* `docs/STEP6_1_PLAN_SHAPE_HARDENING.md` (this record)
* `docs/DECISIONS.md` (D-057)
* `README.md` (status and test count)

No Step 0–5 production or test file changed. No Step 7 production file changed.
No Step 8 production file changed. The Step 8 pipeline change is test-only.

---

## 4. Explicitly untouched layers

* **Steps 0–5:** contracts, configuration, workbook loading, header resolution,
  schema extraction, NLU rules/entities/conditions, semantic fallback,
  confidence calibration and orchestration. No production file, test,
  configuration value, model artefact, training input or threshold was changed.
* **Step 6:** only the two authorized planning modules and their tests changed.
* **Step 7:** `evaluator.py`, `formula/generator.py`, `preflight.py`,
  `writer.py` and `executor.py` were not modified. Their regression suites were
  run unchanged.
* **Step 8:** `pipeline.py` was not modified. Only integration tests and
  documentation changed.
* **Step 8.1:** the audit report `docs/STEP8_1_HARDENING.md` and its verdict were
  preserved as historical evidence and were not rewritten.
* **Step 9:** no UI, HTTP surface, API execute route or second interpretation
  path was added.

---

## 5. Behaviour before versus after

| Query / shape | Before | After |
|---|---|---|
| `sum salary` | Planned, executed | Planned, executed (unchanged) |
| `sum salary sorted by region` | Planned, then `execution_failed` | `planning_rejected` / `invalid-plan` |
| `sum salary sorted descending` (direction only) | `missing-parameter` | `missing-parameter` (unchanged) |
| `sum salary sorted by ghost` (unresolved field) | `unresolved-field` | `unresolved-field` (unchanged) |
| `sort employees by salary descending` | Planned, executed | Planned, executed (unchanged) |
| Filter followed by sort | Planned, executed | Planned, executed (unchanged) |
| Filter/table query without sort | Planned, executed | Planned, executed (unchanged) |
| Schema query | Accepted | Accepted (unchanged) |
| Valid formula write | Accepted | Accepted (unchanged) |
| `VALUE` emit sourced from a table node | Admitted by validation | Rejected by validation |
| `TABLE` emit sourced from scan/filter/sort | Admitted | Admitted (unchanged) |
| `TABLE` emit sourced from aggregate | Admitted | Admitted (unchanged) |
| `FORMULA` emit sourced from a table node | Admitted, late failure possible | Rejected by validation |
| Deserialized plan with incompatible source kind | Admitted | Rejected by the same validator |
| Forged plan id | Rejected | Rejected (unchanged) |

---

## 6. Regression tests

New tests (19):

**Planner**

* `test_aggregate_with_resolved_sort_is_rejected_before_a_sort_node`
* `test_aggregate_with_direction_only_sort_keeps_missing_parameter`
* `test_aggregate_with_unresolved_sort_field_keeps_unresolved_field`
* `test_plain_aggregate_is_still_planned`
* `test_table_sort_is_still_planned`
* `test_filter_followed_by_sort_is_still_planned`

**Validator and serialization**

* `test_validate_plan_rejects_value_emit_sourced_from_a_sort_node`
* `test_validate_plan_rejects_value_emit_sourced_from_a_scan_node`
* `test_validate_plan_checks_an_implicit_value_emit_source`
* `test_validate_plan_accepts_an_implicit_aggregate_value_emit`
* `test_validate_plan_accepts_table_emit_from_a_sort_node`
* `test_validate_plan_accepts_table_emit_from_an_aggregate`
* `test_validate_plan_rejects_formula_emit_sourced_from_a_table_node`
* `test_validate_plan_accepts_formula_emit_from_an_aggregate`
* `test_deserialize_rejects_an_incompatible_emit_source_kind`

**Pipeline integration**

* `test_filtered_sorted_table_query_returns_rows_in_requested_order`
* `test_plain_aggregate_query_still_executes`
* `test_aggregate_with_resolved_sort_is_rejected_before_execution`

**Architecture**

* `test_emit_source_capabilities_match_the_phase_one_shape_matrix`

Existing tests were adjusted only where they constructed a plan shape that the
new contract correctly rejects while testing a different rule. In those cases
the emit kind was corrected to `TABLE` for a table-producing source, or an
aggregate source was added before a `FORMULA` emit. No assertion was removed,
relaxed or replaced with a weaker check.

---

## 7. Verification

Documented Windows PowerShell command, run from `backend/`:

```powershell
$env:PYTHONIOENCODING='utf-8'; ..\.venv\Scripts\python.exe -B -m pytest -q -p no:cacheprovider -o addopts=""
```

Actual results:

```text
Step 6 planning suite:                 129 passed
Step 7 execution/formula suite:        142 passed
Step 8 pipeline integration suite:      17 passed
Architecture suite:                     37 passed
Full backend suite:                    792 passed
Failures/errors:                         0
```

The full-suite baseline was 773 passed at `678b20f`; 19 new regression tests
raise it to 792. No baseline test was removed. `pytest-cov` and `coverage` are
not installed, so no coverage percentage is claimed.

Runtime probe for the defect:

```text
status:          error
error.code:      planning_rejected
message:         invalid-plan: an aggregate result is a scalar, not a table;
                 sorting an aggregate result is not supported
plan_status:     rejected
plan_rejection:  invalid-plan
has_execution:   false
output_exists:   false
json_ok:         true
```

`git diff --check` reports no whitespace errors.

---

## 8. Architecture and scope confirmation

* No AST node kind, emit kind, schema version or plan format was added.
* No raw `OperationPlan` admission path was added; execution still requires a
  validation-issued `ValidatedPlan`.
* No execution-layer import of the NLU package was introduced.
* No new formula-generation, writer or workbook-write path was introduced.
* No second natural-language interpretation path was introduced.
* No network/offline default was changed.
* The Step 8.1 audit record and its non-blocking verdict remain intact.

---

## 9. Remaining limitations

* Aggregate output sorting is intentionally unsupported. The planner now rejects
  it instead of issuing a plan that cannot execute. This applies to every
  aggregate function, including `count`.
* The validator now rejects previously admitted but execution-invalid emit
  shapes. This is a deliberate tightening; no planner-produced valid Phase 1
  shape depends on the old behaviour.
* Unrelated pre-existing observation, not fixed under this milestone: the rules
  NLU can absorb a trailing `sorted by ...` phrase into a text condition value
  for some phrasings, for example
  `show employees where region is West sorted by salary descending` becomes a
  condition value `West sorted by salary`. This is Step 3 interpretation
  behaviour and is outside the Step 6.1 scope; the integration test uses a
  numeric predicate to exercise filter-plus-sort without relying on that
  phrasing.

---

## 10. Independent audit

A fresh independent, read-only audit was run against the final working tree after
the implementation, tests and documentation were complete. It did not edit,
create, delete or commit files, and it re-ran the full suite after the last
production change.

**Verdict: PASS WITH NON-BLOCKING FINDINGS.** No HIGH or MEDIUM findings.

The auditor independently confirmed:

* The baseline defect trace: at `678b20f` the planner appended `SortNode`
  unconditionally when `sort_keys` was non-empty, and validation checked only
  node ordering, so `Emit(VALUE from sort1)` was admitted and failed later in
  `_scalar_for`.
* The final guard is inside `if sort_keys:` immediately before the `SortNode`
  append, so direction-only and unresolved sort evidence keep their prior
  `missing-parameter` / `unresolved-field` rejections. Absent aggregate function
  evidence also keeps `missing-parameter` precedence.
* The validator's source-kind matrix matches evaluator storage: only
  `AggregateNode` produces a scalar; scan, filter, aggregate and sort produce
  frames. Explicit and implicit emit sources are both checked, and
  deserialization still routes through `validate_plan()`.
* End-to-end on a real temporary workbook with execution monkeypatched to a
  sentinel: `sum salary sorted by region` returns
  `planning_rejected` / `invalid-plan`, `execution_calls == 0`, no `execution`
  data, strict JSON serialization succeeds, no output workbook is produced and
  the source hash is unchanged.
* Control queries still execute: `sum salary`, table sort, filter+sort,
  filter-only and schema query.
* Frozen paths are unchanged: no Step 0–5, Step 7 or Step 8 production file
  changed; `pipeline.py`, execution, formula and `schemas/plan.py` are untouched;
  no raw-plan admission, new AST node, schema version or second interpretation
  path was added.
* No assertion was deleted or weakened in the modified tests; shape corrections
  preserve each test's original intent.

Non-blocking findings recorded by the audit:

* **LOW-1:** the architecture matrix test pins the validator constants and their
  internal consistency but does not inspect evaluator storage directly. Drift
  would be caught by behavioural validator tests and the real-workbook probe,
  not by that test alone.
* **LOW-2:** `README.md`, `docs/DECISIONS.md` and this new record were written
  during the audit window; they are documentation-only and contain no executable
  code.
* **LOW-3:** some pre-existing negative fixtures still construct default-`VALUE`
  emits from table sources and pass because their intended error fires earlier
  in validation. No assertion was removed or weakened, but those fixtures are
  now shape-invalid plans.

Audit test results on the final tree (documented environment, from `backend/`):

```text
Step 6 planning suite:                 129 passed
Step 7 execution/formula suite:        142 passed
Step 8 pipeline integration suite:      17 passed
Architecture suite:                     37 passed
Full backend suite:                    792 passed
```

A re-run of the full suite after the final planner guard relocation also
returned **792 passed**.

---

## 11. Historical relationship to Step 8.1

`docs/STEP8_1_HARDENING.md` recorded this defect as an inherited MEDIUM finding
and deliberately deferred it to protect the completed Step 8.1 boundary. This
Step 6.1 record is the separate follow-up remediation. The Step 8.1 document is
not amended or invalidated; it remains the evidence for the state at `2fdd9fe`/
`678b20f` before this remediation.
