# Step 7 Readiness Re-Audit

> **Historical approval record.** The caveats in section 4 were true at this
> checkpoint. Step 8.1 later made evaluated `SortNode` plans work end-to-end and
> swept backups when atomic replacement fails; see
> [`STEP8_1_HARDENING.md`](STEP8_1_HARDENING.md).

**Audit date:** 2026-11-23

**Scope:** remediation of the three blockers in
[`STEP7_READINESS_AUDIT.md`](STEP7_READINESS_AUDIT.md). Step 8 was not started.

**Method:** source inspection, fresh independent read-only audit, adversarial
runtime probes, architecture-guard review, mandatory regression tests, targeted
suite and full backend suite.

## Verdict

**READY FOR APPROVAL.**

All three original blockers are closed. Step 7 is approved as the execution
boundary for Step 6 `ValidatedPlan` tokens. Steps 0–6 remain frozen, no
`pipeline.py`, CLI execute command or API execute endpoint was added, and
execution still never imports `excel_assistant.nlu` or re-reads natural language.

The earlier `NOT READY` verdict in `STEP7_READINESS_AUDIT.md` is superseded by
this re-audit.

---

## 1. Blockers closed

| Blocker | Remediation | Independent verification |
|---|---|---|
| **BLK-1 — stale workbook protection absent** | Added typed `StaleWorkbookError`. `execute_validated_plan_detailed()` checks plan/schema/workbook hashes, workbook id, schema fingerprint and config fingerprint before any write. Missing workbook hashes are rejected. `write_execution_result()` rechecks on-disk identity after the temp save but before backup/replacement. `AuditEntry.workbook_hash` is recorded as a new 12th results column; legacy 11-column sheets receive the missing header without moving old data. | Stale bytes, cross-workbook plans, config/schema drift, missing hash, writer-open staleness, post-save mutation and temp cleanup all produce typed `stale_workbook` failures with no output artifact. Removal of either guard makes the regression tests fail. |
| **BLK-2 — formula/evaluator divergence** | Derived ranges now end at `data_start + row_count - 1`; explicit header overlap is clipped. Filtered `COUNT` always uses `SUMPRODUCT(mask*ISNUMBER(range))`, never `COUNTIFS` over criteria cells. COUNT numeric-only filtering, AVERAGE `ISNUMBER` denominators, blank-inclusive `NEQ`/`NOT_IN`, exact numeric comparisons, case-folded text, deduplicated `IN`, wildcard/operator rejection, ISO date rejection and NaN/error reference rejection are aligned or explicitly typed-rejected. | Paired real-workbook tests cover all supported shapes; repeated generation is deterministic. Lint and docs now state that structural lint does not establish calculation correctness. |
| **BLK-3 — provenance not enforced by token** | Removed the public `issue_validated_plan` export. Added private `_VALIDATION_PROOF`; only `validate_plan()` / `deserialize_plan()` attach it. `require_validation_issued_plan()` enforces it at every Step 7 plan entry point while `require_validated_plan()` remains the Step 6-compatible type gate. | All eight public entry points reject `ValidatedPlan.issue()` tokens with `unvalidated-token`; legitimate validator tokens pass. Architecture guards now detect `ValidatedPlan.issue(...)` calls and forbidden private minting imports. |

---

## 2. Mandatory regression coverage

New and strengthened tests live in:

- `tests/unit/test_execution_blockers.py` — stale bytes, different workbook,
  config/schema drift, missing hash, real mutation before writer open,
  audit hash, writer open/pre-replacement checks, temp cleanup, and unproven
  token rejection at all eight Step 7 entry points.
- `tests/unit/test_execution_evaluator.py` — paired formula/evaluator parity on
  real workbooks, including filtered `COUNT` with and without an aggregate
  field.
- `tests/unit/test_formula_generation.py` — numeric-mask `COUNT`, provenance
  gate and generated-range assertions.
- `tests/architecture/test_execution_step7_boundaries.py` — provenance gate
  calls and token-minting guards.

Guard-removal experiments confirmed the stale-workbook, writer-identity and
provenance tests are load-bearing.

---

## 3. Verification results

```text
Targeted Step 7 + boundary suites: 152 passed
Full backend suite:                737 passed
Failures:                          0
Skipped:                           0
```

The full suite includes all Step 0–6 tests and all architecture guards. No Step
0–6 implementation file was changed and no Step 0–6 test was removed or weakened.

No Step 8 module, CLI command, API endpoint or `pipeline.py` was added.

---

## 4. Non-blocking caveats

These do not affect the approval decision:

- `ValidatedPlan.issue()` remains a Python-level construction primitive; the
  validation proof is a private sentinel, not a cryptographic signature. External
  code that deliberately imports private names can forge a token. Normal imports
  and all Step 7 callers are guarded.
- `SortNode` remains generator-unsupported and produces a typed execution
  failure rather than a formula.
- `lint_formula()` checks structural syntax only, not full Excel grammar or
  calculation correctness.
- Inconclusive optional expected-value comparisons pass with a reported warning.
- The legacy results-sheet header upgrade was verified by runtime probe rather
  than a dedicated checked-in test.

---

## 5. Approval

Step 7 is approved for hand-off. Step 8 must not be started without a separate
authorization.
