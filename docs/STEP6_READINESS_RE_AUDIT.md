# Step 6 Readiness Re-Audit

**Audit date:** 2026-11-22

**Scope:** remediation of the blocking findings in
[`STEP6_ENGINEERING_AUDIT.md`](STEP6_ENGINEERING_AUDIT.md); Step 7 was not
started.

**Method:** source inspection, migrated and new regression tests, adversarial
runtime probes, stdlib `trace` line coverage, architecture-guard review, and a
full-suite run.

## Verdict

**Step 6 is execution-ready. Step 7 may be authorized.**

All six blocking findings from the first audit are closed and independently
verified. The validated-plan token is now the only accepted execution hand-off,
the independent validator rejects every invalid AST condition identified in the
first audit, malformed inputs produce typed rejections, planner traces are
request-local, and plan identity is content-addressed.

Step 7 must still consume only a `ValidatedPlan` through
`require_validated_plan()` / `validated_plan_from_outcome()`. No executor,
formula generation, evaluation or workbook write was added in this remediation.

---

## 1. Blocking findings closed

| Audit finding | Remediation | Verification |
|---|---|---|
| **S1 HIGH — no enforced validated-plan hand-off** | Added frozen `ValidatedPlan` with a module-private issuance token. `validate_plan()` is the sole issuer. `deserialize_plan(payload, config, schema)` is now a full validation boundary and returns only a `ValidatedPlan`. `require_validated_plan()` and `validated_plan_from_outcome()` reject raw `OperationPlan`, dicts and look-alikes. | `DESER_LOOKUP` and `EXECUTION_BOUNDARY_RAW` probes return typed `invalid-plan` / `phase-gated` rejections; architecture and unit tests cover the boundary. |
| **S2 HIGH — validator accepted invalid ASTs** | Added node reachability, single-sheet field scope, bounded A1/range parsing, supported schema version, `BETWEEN` ordering, real ISO date parsing and numeric aggregate-reference comparisons. | All eight original probe cases now produce typed rejections; 14 additional validation edge tests added. |
| **S3 MEDIUM — raw exceptions and dict coercion** | `validate_plan()` rejects non-`OperationPlan` inputs immediately. Deserialization validates string keys, finite numbers, circular references and canonical shape before contract validation. Oversized integers are typed `INVALID_VALUE`. | `OVERSIZE_INT`, `MIXED_KEYS`, `NAN_PAYLOAD`, `VALIDATE_DICT` probes all typed; no raw exception leaked. |
| **S4 MEDIUM — planner shared state** | Removed `_last_traces`. `_build_plan()` returns `(plan, traces)`; `plan()` keeps traces local and preserves them on build-time and validation-time rejections. | Sequential and 12-task concurrent shared-planner tests assert per-request traces; unreliable-schema rejection preserves traces. |
| **S5 MEDIUM — plan identity not content-addressed** | Added `canonical_digest`, `ast_content_hash`, `plan_id_from_ast` and `OperationPlan.from_nodes`. `plan_id` is derived from `{schema_version, nodes}`; query, intent, workbook and phase are provenance only. | `PLAN_ID_COLLISION` probe reports distinct ids/hashes for differing ASTs; identical ASTs with different raw queries share id/hash. |
| **S6 MEDIUM — narrow architecture guards** | Added guards for dynamic imports/calls, hidden reads, environment access, formula/writer dynamic dispatch, and raw `OperationPlan` annotations in `execution/`. | New architecture suite passes; `execution/` still contains no execution logic and no raw-plan entry point. |

### Adversarial probe results

```text
DESER_LOOKUP:          TYPED phase-gated
OVERSIZE_INT:          rejected invalid-value
MIXED_KEYS:            TYPED invalid-plan
NAN_PAYLOAD:           TYPED invalid-plan
AGG_TEXT_REF:          TYPED invalid-field-type
OUT_OF_GRID_WRITE:     TYPED invalid-plan
ORPHAN_NODE:           TYPED invalid-plan
CROSS_SHEET_FIELD:     TYPED invalid-plan
INVALID_SCAN_RANGE:    TYPED invalid-plan
BAD_SCHEMA_VERSION:    TYPED invalid-plan
INVERTED_BETWEEN:      TYPED invalid-value
INVALID_DATE_LITERAL:  TYPED invalid-value
PLAN_ID_COLLISION:     distinct_ids=True distinct_hashes=True
VALIDATE_DICT:         TYPED invalid-plan
EXECUTION_BOUNDARY_RAW:TYPED invalid-plan
```

---

## 2. Eight invalid AST conditions

| Audit condition | Result |
|---|---|
| Orphan/unreachable nodes | Rejected by backward reachability walk from the terminal. |
| Cross-sheet field references | Rejected against the single scanned sheet. |
| Out-of-grid A1 coordinates | Rejected with Excel bounds `XFD` / `1,048,576`. |
| Arbitrary `ScanNode.cell_range` | Rejected by canonical A1 range parser. |
| Unsupported `schema_version` | Only version `1` is accepted. |
| Inverted `BETWEEN` bounds | Rejected with typed `INVALID_VALUE`. |
| Invalid calendar dates | Parsed with `date`/`datetime.fromisoformat`; invalid dates rejected. |
| Text field compared with aggregate output | Aggregate-reference comparisons require a numeric field. |

Regression tests for each condition live in
`tests/unit/test_planning_hardening.py`, with additional branches in
`tests/unit/test_planning_validation_edges.py`.

---

## 3. Validated-plan boundary

```text
ConfidenceDecision + WorkbookSchema + AppConfig
  -> OperationPlanner
  -> validate_plan(OperationPlan, config, schema)   [sole token issuer]
  -> ValidatedPlan                                  [frozen proof + fingerprints]
  -> require_validated_plan(value)                  [execution admission gate]
  -> Step 7 executor                                [not implemented]
```

`ValidatedPlan` is opaque: direct construction from a raw AST raises `TypeError`.
It exposes read-only AST delegation (`nodes`, `node()`, `node_kinds()`,
`content_hash()`, etc.), the immutable raw AST via `.plan`, and binding
fingerprints for plan, config and schema. Python cannot make the module-private
issuance token impossible to import, so opacity is a strong API invariant rather
than a security sandbox; runtime admission is an exact `isinstance` check.

`deserialize_plan()` no longer returns a raw AST. It validates the reconstructed
plan with the same gate as local planning, so serialized input cannot bypass the
validator.

---

## 4. Determinism and no-repair discipline

* `plan_id` and `content_hash()` both derive from the canonical AST payload.
* Canonical JSON remains sorted, compact and non-finite-rejecting.
* `validate_plan()` returns the same underlying immutable `OperationPlan`; it
  never copies, normalizes or repairs it.
* Planner field resolution remains staged and ambiguity-preserving.
* Normal planning and the new plan identity were checked across multiple
  `PYTHONHASHSEED` values; outputs were identical.
* Shared `OperationPlanner` instances produced no trace cross-talk, including
  under concurrent use.

---

## 5. Test and coverage evidence

All commands were run from `backend/`.

```powershell
$env:PYTHONIOENCODING='utf-8'
..\.venv\Scripts\python.exe -m pytest -q -o addopts=""
```

Step 6-specific suites (schemas, resolution, validation, validation edges,
planner, translation/types, hardening, planning flow, architecture): **132
passed**.

Full suite: **594 passed in 29.55s** (final confirmation: `594 passed in
27.38s`; earlier `580 passed in 37.18s` before the last edge-test addition).
This comprises the frozen Checkpoint E
suite plus the expanded Step 6 suite; no Step 0–5 test was removed or weakened.

Line coverage of Step 6 modules under the 132-test Step 6 suite, measured with
stdlib `trace`:

| Module | Covered lines | Previous |
|---|---:|---:|
| `planning/validation.py` | **365/447 (81.7%)** | 227/328 (69.2%) |
| `planning/types.py` | 88/91 (96.7%) | 75/77 (97.4%) |
| `planning/translation.py` | 42/47 (89.4%) | unchanged |
| `planning/resolution.py` | 210/248 (84.7%) | unchanged |
| `planning/planner.py` | 337/404 (83.4%) | 339/404 (83.9%) |
| `planning/serialization.py` | 89/115 (77.4%) | 44/53 (83.0%) |
| `planning/a1.py` | 59/87 (67.8%) | new module |
| `schemas/planning.py` | 173/222 (77.9%) | 59/61 (96.7%) |

Percentages for rewritten modules are not directly comparable because new
branches were added. The key target from the first audit — validation coverage
materially above 69.2% — is met at 81.7%.

---

## 6. Files changed in remediation

| File | Change |
|---|---|
| `schemas/plan.py` | AST digest helpers, content-addressed `plan_id`, `OperationPlan.from_nodes`. |
| `schemas/planning.py` | `ValidatedPlan`, issuance API, execution boundary helpers, outcome migration. |
| `schemas/__init__.py`, `planning/__init__.py` | Export the new contract API. |
| `planning/a1.py` | New bounded A1 cell/range parser. |
| `planning/validation.py` | Full independent gate hardening; sole token issuer. |
| `planning/types.py` | Overflow-safe finite check and strict ISO date parsing. |
| `planning/planner.py` | Request-local traces, preserved rejection traces, content-addressed ids. |
| `planning/errors.py` | Trace transport helpers for typed planning errors. |
| `planning/serialization.py` | Typed malformed-input handling and full validation on deserialization. |
| `tests/unit/test_planning_hardening.py` | Regression tests for all blocking findings. |
| `tests/unit/test_planning_validation_edges.py` | Additional independent-validation branch coverage. |
| `tests/architecture/test_planning_execution_boundary.py` | Execution hand-off guards. |
| Existing Step 6 tests/docs | Migrated to `ValidatedPlan` and the three-argument deserializer. |

---

## 7. Remaining non-blocking limitations

* There is still no executor, formula emitter, evaluator or workbook writer;
  Step 7 remains unimplemented by design.
* `ValidatedPlan` opacity is best-effort Python encapsulation, not a hostile-code
  security boundary. The architecture test forbids production execution code from
  accepting raw `OperationPlan`.
* `PlanRejectionReason.FORMULA_COMPATIBILITY` and
  `FormulaConfig.compatibility` remain unwired until formula generation exists.
* Sheet-name uniqueness in Step 1 is still case-sensitive, although Step 6 now
  rejects ambiguous sheet hints deterministically.
* Semantic field candidates and HITL clarification-to-plan conversion remain out
  of scope.

None of these block Step 7. The execution layer must preserve the new admission
contract: accept only validated tokens, call `require_validated_plan()`, and
never bypass `validate_plan()`.

## 8. Authorization statement

The Step 6 foundations are **ready for Step 7 development**. This report does
not implement or authorize any workbook operation; it only establishes that the
validation hand-off and AST integrity gates are adequate for a future executor
to be built against.
