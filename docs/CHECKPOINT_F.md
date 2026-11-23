# Checkpoint F — Planning and Validated Operation AST

**Status: COMPLETE AND READY FOR REVIEW.** Step 6 is implemented and tested.
Step 7 (formula generation and execution) has not been started.

> **Post-checkpoint audits:** the initial independent audit found execution
> boundary weaknesses; all blocking findings were remediated and verified in
> [`STEP6_READINESS_RE_AUDIT.md`](STEP6_READINESS_RE_AUDIT.md). Step 6 is now
> **execution-ready**; Step 7 remains not started.

Step 6 adds a deterministic bridge between the frozen Step 5 confidence decision
and a future executor:

```text
ConfidenceDecision + WorkbookSchema + AppConfig
  → OperationPlanner
  → candidate OperationPlan
  → independent validate_plan()
  → ValidatedPlan token (same immutable AST + fingerprints)
  → PlanningOutcome(PLANNED, validated token, evidence)
```

The planner does not reinterpret natural language. It consumes the existing
`NLUResult` evidence and `ConfidenceDecision` unchanged. The validator does not
repair a bad plan by guessing a field, operator, value, target or node. A rejected
outcome carries typed reasons, original warnings, resolution traces and details;
it never carries a partial or corrected AST.

---

## 1. Step 5 lock checks reconfirmed

Steps 0–5 remain frozen and were not redesigned. The five Checkpoint E locks were
rechecked before Step 6 was built:

| Lock | Confirmation | Evidence |
|---|---|---|
| Calibration split integrity | Temperature scaling was fitted only on the deterministic stratified held-out split. The disjoint 72-example probe set was used only for reliability/policy measurement. | `build_calibration_profile()` calls `fit_temperature()` with held-out raw scores and truths; `test_temperature_fit_uses_only_the_deterministic_holdout_split` spies on those inputs. |
| Artefact reproducibility | `calibrate-confidence` regenerates the bundle locally from committed datasets; dataset, config, model bytes and model kind are fingerprinted and verified on load. | `test_calibration_bundle_is_reproducible_and_hash_verified`, `test_verify_profile_detects_config_drift`, `test_verify_profile_detects_dataset_drift`, `test_verify_profile_detects_model_artefact_drift`. |
| Inclusive `0.40 / 0.70 / 0.90` and gap `0.30` boundaries | Rejection is strictly below `0.40`; `0.40` is `LOW`/`CLARIFY`, `0.70` is `MEDIUM`, and `0.90` with top-two gap exactly `0.30` is `HIGH`. | `test_calibrated_thresholds_are_inclusive_boundaries`; Checkpoint E §7. |
| Rules-only fallback | Missing, disabled, corrupt or drifted model/calibration artefacts degrade to a rules-only `CLARIFY`. No semantic-origin decision can `PROCEED`. | `test_missing_model_degrades_to_rules_clarification`, `test_corrupt_model_artifact_degrades_without_raising`, `test_semantic_disabled_skips_model_entirely`, `test_only_rules_can_produce_proceed`. |
| No hidden execution | Step 5 returns decisions/responses only; it does not import execution or workbook writers and performs no file writes. | `test_confidence_layer_has_no_hidden_workbook_execution`; Step 5 architecture guards. |

Historical Step 5 evidence remains: **62 targeted lock-check tests passed** and
the full suite was **462 passed** when Checkpoint E was locked.

---

## 2. Boundaries

| Layer | Input | Output | Must not |
|---|---|---|---|
| Orchestration (Step 5) | `NLUResult` from unchanged `interpret_query` | `ConfidenceDecision` / `AssistantResponse` | Execute, invent parameters or emit a semantic `PROCEED` |
| Planning (Step 6) | Rules-origin `PROCEED` decision, `WorkbookSchema`, `AppConfig` | `PlanningOutcome` with a candidate AST or typed rejection | Re-read/parse the query, open a workbook, generate formula text, execute |
| Validation (Step 6) | Candidate `OperationPlan`, config, schema | `ValidatedPlan` token wrapping the same immutable AST; typed `PlanningError` on failure | Mutate, normalise or repair an invalid plan; issue a token without validation |
| Execution (Step 7) | Only a `PLANNED` outcome whose plan passed validation | Planned workbook effects | Re-interpret language or bypass the validator |

Only `PlanStatus.PLANNED` outcomes expose a `ValidatedPlan` token wrapping the
immutable `OperationPlan`. A rejected outcome has `plan=None`, a required
`PlanRejectionReason`, explanatory reasons and all carried evidence. Execution
entry points must call `require_validated_plan()` or
`validated_plan_from_outcome()`; a raw `OperationPlan` is rejected. This makes
the validated AST token the single hand-off boundary for a future executor.

### Planner gate order

1. Require `Decision.PROCEED`.
2. Require `ConfidenceSource.RULES` and `model_prediction is None`.
3. Reject Step 3/5 blocker warnings or `ConfidenceDecision.conflicts`.
4. Build only a supported Phase 1 AST from existing NLU evidence.
5. Run `validate_plan()` on the complete candidate.
6. Return `PLANNED` only if both planning and validation succeeded.

The Step 3 blocker strings preserved by the planner include
`unsupported-aggregate`, `operation-negated`, `intent-not-recognized`,
`multiple-aggregate-functions`, `intent-ambiguity`, `unresolved-filter-field`,
`missing-value-filter` and `ambiguous-exclusion-field`. They are copied into
`PlanningOutcome.warnings` even on rejection.

---

## 3. Implementation map

| File | Responsibility |
|---|---|
| `backend/excel_assistant/config.py` | Adds `PlanningConfig` (`fuzzy_threshold`, `max_candidates`), wired into `AppConfig.planning` with `EXCEL_ASSISTANT_PLANNING_*` overrides. No confidence threshold changed. |
| `backend/excel_assistant/schemas/planning.py` | Adds `PlanStatus`, `PlanRejectionReason`, `PlanningOutcome`, opaque `ValidatedPlan`, execution admission helpers and a non-executable `to_error_payload()`. |
| `backend/excel_assistant/planning/a1.py` | Shared bounded A1 cell/range parser with Excel grid limits. |
| `backend/excel_assistant/planning/errors.py` | Typed planning/validation errors with stable details and trace transport. |
| `backend/excel_assistant/planning/resolution.py` | Deterministic staged field resolution: prior Step 3 resolution → exact → normalized → alias → fuzzy. Ties are ambiguities, not first-match choices. |
| `backend/excel_assistant/planning/types.py` | Literal and operator compatibility checks; no coercion. |
| `backend/excel_assistant/planning/translation.py` | `ConditionSpec` / `ConditionGroup` → AST `Condition` / `FilterGroup`, preserving operator, values, bounds and negation shape. |
| `backend/excel_assistant/planning/validation.py` | Independent structural, type, workbook, reachability, A1-bound, terminal-node and phase gate; sole `ValidatedPlan` issuer. |
| `backend/excel_assistant/planning/serialization.py` | Canonical JSON round-trip, typed malformed-input rejection and deserialization through the full validation gate. |
| `backend/excel_assistant/planning/planner.py` | `OperationPlanner` / `plan_operation()` composition and typed rejections. |
| `backend/excel_assistant/planning/__init__.py` | Small public planning surface. |
| `backend/excel_assistant/schemas/plan.py` | Reused the existing Step 1 AST vocabulary and `validate_phase()`; no new node kinds introduced. |

Reused Step 0–5 contracts: `ConditionSpec`, `ConditionGroup`, `SortSpec`,
`DetectedEntity`, resolution traces, `Intent`, `WorkbookSchema`/`ColumnMeta`,
`ConfidenceDecision`, `ConfidenceSource` and all locked confidence thresholds.

Supported Phase 1 intents are `AGGREGATE`, `FILTER_ROWS`, `SORT_ROWS`,
`FORMULA_WRITE` and `SCHEMA_QUERY`. `LOOKUP`, `CREATE_CHART`, `PIVOT_SUMMARY`,
`UNKNOWN` and any future-phase node kind are rejected without substitution.

### Planning rules

* Aggregate functions are limited to `sum`, `average`, `count`, `min` and `max`;
  non-`count` aggregates require an explicit target field.
* A sort whose `SortSpec.field` is unresolved is rejected rather than silently
  using aggregate output as the key.
* A formula write requires an explicit A1 target cell. Multiple or malformed
  targets are rejected; no target is inferred from the query or sheet layout.
* `EmitKind.FORMULA` must be followed by a `WriteNode` with
  `WriteContent.FORMULA`. The plan carries an intent to emit a formula; it does
  not contain formula text.
* An unreliable workbook schema blocks all plans when
  `schema_validity_required` is enabled.
* Canonical serialization rejects unknown, missing or coerced fields.

---

## 4. AST examples

### 4.1 Accepted plan

Query: `sum salary where region is West`, with a rules-origin `PROCEED` decision
and a workbook containing numeric `salary` at `Employees!A` and text `region` at
`Employees!B`.

```json
{
  "nodes": [
    {
      "cell_range": null,
      "id": "scan1",
      "node": "scan",
      "sheet": "Employees"
    },
    {
      "combine": "and",
      "condition_tree": null,
      "conditions": [
        {
          "field": {
            "header": "region",
            "key": "Employees!B",
            "qualified_name": "Employees.region",
            "sheet": "Employees"
          },
          "kind": "condition",
          "operator": "eq",
          "reference_node": null,
          "upper_value": null,
          "value": "West",
          "values": []
        }
      ],
      "id": "filter1",
      "node": "filter"
    },
    {
      "field": {
        "header": "salary",
        "key": "Employees!A",
        "qualified_name": "Employees.salary",
        "sheet": "Employees"
      },
      "function": "sum",
      "id": "aggregate1",
      "node": "aggregate",
      "output_alias": null
    },
    {
      "id": "emit1",
      "kind": "value",
      "node": "emit",
      "source_node": "aggregate1"
    }
  ],
  "plan_id": "plan-87de608348e70d15",
  "query": "sum salary where region is West",
  "schema_version": 1
}
```

`PlanningOutcome.plan_hash` is the plan's deterministic `content_hash()`;
`serialize_plan()` preserves every field in canonical JSON.

### 4.2 Rejected plans and validation failures

| Input | Outcome | Reason |
|---|---|---|
| `show top 5 salaries` with a sort that has no field | `REJECTED` | `missing-parameter`: the planner does not infer an aggregate output as a sort key. |
| `write formula to sum sales where region is West` with no target cell | `REJECTED` | `missing-parameter`: no explicit target cell was supplied. |
| Semantic-origin decision with calibrated score `0.99` | `REJECTED` | `semantic-origin`; advisory predictions cannot authorise a plan. |
| `do not sum salary` forced to the planner with a fabricated `PROCEED` | `REJECTED` | `blocked-evidence`; the original `operation-negated` warning is preserved. |
| `draw a chart of revenue` | `REJECTED` | `decision-not-proceed` from Step 5; if forced, `phase-gated` with required phase 3. |
| AST referencing `Employees!Z` when the schema has no such column | `PlanningError` | `invalid-plan`: unknown field; no candidate is substituted. |
| Ordered operator (`gt`) on a text column | `PlanningError` | `invalid-operator`; the validator rejects rather than coercing. |
| `ChartNode`, `LookupNode` or other future node kind | `PlanningError` | `phase-gated`; future operations stay blocked even if config phase is raised. |
| Extra/missing/coerced serialized field | `PlanningError` | `invalid-plan`; canonical deserialization refuses to repair the payload. |

Negation is preserved structurally: a negated `between` becomes a `FilterGroup`
with `negated=True` containing the unchanged `between` leaf; it is not rewritten
to `not_in`. Nested AND/OR groups keep their shape and logical operators.

---

## 5. Test evidence

All Step 6 tests were run from `backend/`.

| Test file | Tests | Coverage |
|---|---:|---|
| `tests/unit/test_planning_schemas.py` | 8 | Config defaults/env validation, planning outcome invariants, validated-plan token and canonical serialization |
| `tests/unit/test_planning_resolution.py` | 8 | Staged resolution, aliases, ambiguity, traces, confidence gate and prior Step 3 resolutions |
| `tests/unit/test_planning_validation.py` | 17 | Independent validation, phase gates, unreliable schema, types, references, terminal nodes and no-repair failures |
| `tests/unit/test_planning_validation_edges.py` | 14 | Additional validator branches: scan/terminal shape, aggregate types, sort/write payloads, condition groups and config override |
| `tests/unit/test_planning_planner.py` | 15 | Gate order, typed rejections, blocked evidence, deterministic plans, supported intents and write targets |
| `tests/unit/test_planning_translation_types.py` | 30 | Condition/group translation, negation/bounds preservation, literal and operator compatibility |
| `tests/unit/test_planning_hardening.py` | 20 | Eight invalid AST conditions, typed failures, content identity, traces and validated deserialization |
| `tests/integration/test_planning_flow.py` | 11 | Real rules + Step 5 + planner flow, serialization round-trip and no file I/O |
| `tests/architecture/test_planning_boundaries.py` | 5 | Forbidden imports/writes/formula text, no private AST classes, light offline import |
| `tests/architecture/test_planning_execution_boundary.py` | 4 | Dynamic imports/writes, execution raw-plan rejection and validated boundary helper |
| **Step 6 total** | **132** | — |

Additional relevant guards already in the suite:
`tests/architecture/test_import_guards.py::test_package_contains_a_real_end_to_end_pipeline`
now requires that any Step 8 `pipeline.py` joins the real orchestration,
planning, validation-token and execution stages instead of being a placeholder.

Notable integration cases use real `interpret_query` output through
`ConfidenceOrchestrator`:

* filter, aggregate+filter, OR group, negated `between` and sort produce valid
  plans;
* `show top 5 salaries` and targetless formula writes are rejected without
  inferred fields;
* original `operation-negated` evidence survives both blocked and forced paths;
* future-phase intents are blocked by Step 5 and again by the planner/validator;
* repeated planning is deterministic and a plan survives canonical JSON
  round-trip;
* replacing `builtins.open` with a failing stub does not affect planning.

### Full suite

```powershell
cd backend
$env:PYTHONIOENCODING='utf-8'
..\.venv\Scripts\python.exe -m pytest -q -o addopts=""
```

Result after the post-audit remediation: **594 passed in 29.55s** (final
confirmation: `594 passed in 27.38s`). Earlier identical runs were
`556 passed in 19.77s`, then `580 passed in 37.18s`, as the hardening suites were
added.

The final total comprises the frozen 462-test suite at Checkpoint E plus 132
Step 6 tests. No Step 0–5 test was removed or weakened.

---

## 6. Documentation updated

* `README.md` — Step 6 status, planning layout, usage example, planning config
  variables and checkpoint link.
* `docs/ARCHITECTURE.md` — planner/validator/executor boundaries and a Step 6
  section; checkpoint table updated to E locked and F complete.
* `docs/DECISIONS.md` — Step 6 decisions D-046 through D-053.
* `docs/STEP6_ENGINEERING_AUDIT.md` — initial independent audit.
* `docs/STEP6_READINESS_RE_AUDIT.md` — remediation evidence and Step 7
  authorization statement.
* This file — the Checkpoint F implementation record.

---

## 7. Known limitations

* No formula strings are generated and no workbook is read or written by the
  planner. `EmitKind.FORMULA` and `WriteContent.FORMULA` are structural intent
  only.
* No execution layer, evaluation, write safety, CLI `plan` command or API
  planning endpoint was added in Step 6.
* Only the listed Phase 1 intents and node kinds are supported. Lookups, charts,
  pivots and joins remain phase-gated and are not partially planned.
* `SCHEMA_QUERY` plans a scan plus a table emit; no separate schema-projection
  node was introduced.
* Sort limits are carried when a resolved sort field exists. Aggregate-output
  sorting without a field is rejected, not inferred.
* Field resolution stops at deterministic fuzzy header matching; semantic field
  candidates are never used to authorise a plan. Ambiguous ties are rejected.
* There is no HITL resume/confirmation flow that converts a clarification into a
  plan. A later approved confirmation would have to produce new rules-backed
  evidence; the planner will not reinterpret the old query.
* `PlanningOutcome.details` is diagnostic only and never forms part of the
  executable AST.

Step 7 is intentionally out of scope.
