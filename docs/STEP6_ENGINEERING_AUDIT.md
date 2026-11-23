# Step 6 Independent Engineering Audit

> **Remediation complete.** All blocking findings below were fixed and verified
> in [`STEP6_READINESS_RE_AUDIT.md`](STEP6_READINESS_RE_AUDIT.md). Step 6 is now
> execution-ready.

**Audit date:** 2026-11-22

**Scope:** Step 6 planning layer only; Steps 0–5 treated as frozen.

**Method:** static code review, targeted adversarial probes, stdlib `trace` line
coverage, architecture-guard review, and full-suite execution.

**Production changes made during the audit:** none.

## Verdict

**Do not authorize Step 7 yet.** The normal planner path is clean and the 556-test
suite passes, but the execution-facing boundary is not yet hermetic. In
particular:

1. `deserialize_plan()` returns an `OperationPlan` without semantic validation,
   so a future executor could receive a phase-2 lookup or an otherwise invalid
   AST if it trusts deserialization alone.
2. The independent validator accepts several structurally or semantically
   invalid plans that were confirmed by direct probes.
3. Malformed evidence or payloads can raise raw `OverflowError`, `TypeError` or
   `ValueError` instead of typed planning rejections.
4. The planner carries mutable per-instance state, and `plan_id` is not
   content-addressed.

These are fixable before Step 7. The audit does **not** find evidence that Steps
0–5 were redesigned or that the planner performed hidden execution, query
reinterpretation or formula generation.

---

## 1. Evidence reviewed

### Test execution

```powershell
cd backend
$env:PYTHONIOENCODING='utf-8'
..\.venv\Scripts\python.exe -m pytest -q -o addopts=""
```

Result: **556 passed in 19.77s**.

The 94 Step 6 tests also pass in isolation. Full-suite success is a necessary
baseline but is not sufficient for execution readiness: the issues below were
found by adversarial inputs not represented in the suite.

### Line coverage of Step 6 modules

Measured with Python's stdlib `trace` while running only the 94 Step 6 tests.
These are line-coverage numbers, not branch coverage.

| Module | Covered lines |
|---|---:|
| `planning/validation.py` | 227/328 (69.2%) |
| `planning/types.py` | 75/77 (97.4%) |
| `schemas/planning.py` | 59/61 (96.7%) |
| `planning/translation.py` | 42/47 (89.4%) |
| `planning/errors.py` | 25/29 (86.2%) |
| `planning/__init__.py` | 6/7 (85.7%) |
| `planning/planner.py` | 339/404 (83.9%) |
| `planning/resolution.py` | 210/248 (84.7%) |
| `planning/serialization.py` | 44/53 (83.0%) |

`validation.py` is the weakest covered module and also the module with the most
confirmed gaps.

### Confirmed adversarial probe outcomes

| Probe | Observed result |
|---|---|
| Canonical payload with a Phase 2 `LookupNode` | `deserialize_plan()` returned it with `required_phase=2`; `validate_plan()` rejects it only if called separately |
| Literal `10**400` in a filter | `OverflowError: int too large to convert to float` |
| Deserialization payload with mixed str/int keys | `TypeError: '<' not supported between instances of 'int' and 'str'` |
| Deserialization payload containing `NaN` | `ValueError: Out of range float values are not JSON compliant: nan` |
| Text field compared against an aggregate reference | `validate_plan()` **ACCEPTED** |
| Write target `ZZZ9999999` | `validate_plan()` **ACCEPTED** |
| Orphan aggregate node not feeding the terminal | `validate_plan()` **ACCEPTED** |
| Field from `Other!A` while scanning `Employees` | `validate_plan()` **ACCEPTED** |
| Scan `cell_range="NOT_A_RANGE"` | `validate_plan()` **ACCEPTED** |
| `schema_version=999` | `validate_plan()` **ACCEPTED** |
| `BETWEEN` with lower `200`, upper `100` | `validate_plan()` **ACCEPTED** |
| Date literal `2026-13-45` on a DATE column | `validate_plan()` **ACCEPTED** |
| Two ASTs differing only in filter value but same query/intent/workbook | Same `plan_id`, different `plan_hash` |
| `validate_plan(dict_payload, ...)` | Returned a new `OperationPlan`; input was coerced |

---

## 2. Positive findings

### Security and hidden execution

* No `eval`, `exec`, `compile`, dynamic import, subprocess, socket, HTTP client,
  workbook writer or file write exists in `excel_assistant/planning/`.
* No heavy ML/spaCy/pandas/openpyxl imports exist in the planning package.
* `planning/planner.py` consumes `decision.result`; it does not call
  `interpret_query` or parse `raw_query`. The only query use is provenance in
  `OperationPlan.query` and `plan_id`.
* `EmitKind.FORMULA` and `WriteContent.FORMULA` are structural; no formula text
  is generated and the architecture guard rejects formula-string literals.
* No placeholder `pipeline.py` exists.

### AST and workbook consistency on the normal path

* Planner gate order is correct: `PROCEED` → rules origin/no model → blockers →
  build → validate.
* Planner-produced field refs carry key, sheet and original header from actual
  workbook metadata.
* Ambiguous columns, low-confidence entities, missing sort fields and missing
  write targets are rejected on the normal path.
* `validate_plan()` returns the identical plan object on success and never
  mutates it; translation copies operators and values verbatim.
* `schema.is_reliable=False` blocks all plans when the locked config requires it.

### Deterministic behavior

* Repeated planning in-process returns equal outcomes and equal canonical plan
  JSON.
* Normal planning produced identical `plan_id` and `plan_hash` across
  `PYTHONHASHSEED=1..6`.
* Resolver tie-breaks sort by `(-score, key)`; canonical JSON uses sorted keys and
  compact separators.

### Frozen-boundary preservation

* No Step 0–5 contract was changed to make Step 6 work.
* Step 5 thresholds and rules-first/semantic-advisory policy remain intact.
* Future-phase intents remain blocked by both Step 5 and Step 6.

---

## 3. Findings

Severity is expressed in terms of readiness for Step 7 execution work.

### S1 — HIGH — No enforced validated-plan boundary

`planning/serialization.py:40–71` rebuilds a Pydantic-valid `OperationPlan` and
checks exact field round-tripping, but does not call `validate_plan()`. A
canonical payload containing a Phase 2 `LookupNode` deserializes successfully;
only a separate, easily forgotten call rejects it.

There is currently no executor and no `ValidatedPlan` token, so exploitation
requires a future caller to skip validation. That is exactly the mistake Step 7
must be designed to prevent.

**Recommendation.** Make validation an unavoidable part of the hand-off:
require `config` + `schema` in `deserialize_plan()` and call `validate_plan()`,
or introduce an opaque `ValidatedPlan` wrapper that only `validate_plan()` can
create and that execution entry points require. Add a test that every plan
entry point into execution rejects an invalid AST.

### S2 — HIGH — Independent gate accepts invalid ASTs

Confirmed accepted by `validate_plan()`:

* orphan nodes unreachable from the terminal (`validation.py:308–421`);
* cross-sheet field refs under a single-sheet scan (`validation.py:64–93`);
* out-of-grid write targets such as `ZZZ9999999` (`validation.py:46,247–257`);
* arbitrary `ScanNode.cell_range` strings (`validation.py:334–335`);
* unsupported `schema_version=999` (`schemas/plan.py:369`);
* inverted `BETWEEN` bounds (`validation.py:154–177`);
* invalid calendar dates such as `2026-13-45` (`types.py:20–22`);
* text field compared against an aggregate output (`validation.py:122–151`).

The normal planner avoids most of these, but the validator is documented as an
independent gate and is the last line of defence before execution.

**Recommendation.** Add: terminal reachability walk; Phase 1 single-sheet scope;
shared Excel A1/grid validation (column ≤ `XFD`, row ≤ `1,048,576`) for scan
ranges and write targets; supported `schema_version` enforcement; ordered
`BETWEEN` bounds; `date.fromisoformat`/`datetime.fromisoformat` parsing; and a
numeric-field requirement for aggregate-reference comparisons.

### S3 — MEDIUM — Typed-rejection contract can be broken by malformed inputs

Confirmed raw exceptions:

* `is_finite_number()` converts arbitrarily large ints with `float()`;
  `10**400` raises `OverflowError` (`types.py:45–52`).
* `deserialize_plan()` calls `canonical_json()` on a dict with mixed key types;
  raises `TypeError` (`serialization.py:65–66`).
* `canonical_json(..., allow_nan=False)` raises `ValueError` for a `NaN` payload
  (`serialization.py:17–26,65–66`).
* `validate_plan()` accepts a raw dict and returns a coerced `OperationPlan`,
  contradicting the documented no-repair/no-coercion boundary
  (`validation.py:271–275`).

**Recommendation.** Guard integer magnitude before conversion; require all
payload keys to be strings; wrap `TypeError`/`ValueError` from canonicalization
into `PlanRejectionReason.INVALID_PLAN`; and make `validate_plan()` accept only
an already-constructed `OperationPlan` (typed rejection otherwise).

### S4 — MEDIUM — Planner instance state is not pure or thread-safe

`planner.py:135,202,266,350` initializes, overwrites and reads
`self._last_traces`. A shared `OperationPlanner` can cross traces between
concurrent plans, and all rejection paths drop resolver traces because they
reuse the initial local `traces=()`.

**Recommendation.** Have `_build_plan()` return `(plan, traces)` and keep both in
the `plan()` frame. Pass the same traces into `_reject()` on failures. This also
makes `OperationPlanner` safely reusable.

### S5 — MEDIUM — `plan_id` is not content-addressed

`planner.py:540–551` hashes only query, intent, workbook identity and phase.
Two plans for the same query/intent/workbook with different filter values
receive the same `plan_id` but different `plan_hash`. Audit records that store
`plan_id` plus `ast_hash` can therefore be ambiguous at the identifier level.

`content_hash()` (`schemas/plan.py:411–419`) also excludes `plan_id`, `query`
and workbook hash, while `plan_fingerprint()` includes the full envelope. This
split is not documented or tested.

**Recommendation.** Derive `plan_id` from the final plan content after nodes are
built, and document/test the distinct roles of `plan_id`, `content_hash()` and
`plan_fingerprint()`.

### S6 — MEDIUM — Architecture guards are narrow

`tests/architecture/test_planning_boundaries.py` scans literal import prefixes,
a fixed list of call names and three formula prefixes. It does not detect
`importlib.import_module`, dynamic `getattr` calls, transitive imports through
other packages, file reads, or most formula-string construction. Existing
`test_import_guards.py` checks that execution does not import NLU, but not that
execution requires a validated plan.

**Recommendation.** Extend guards to dynamic import/call patterns, forbidden
filesystem reads/environment access inside `planning/`, and an execution-boundary
test for S1. Broaden formula detection or forbid string building that resembles
formula assembly.

### S7 — LOW — Sheet-name uniqueness is case-sensitive

`schemas/workbook.py:216–220` compares sheet names with exact case, while
`WorkbookSchema.sheet()` at `:237–242` resolves case-insensitively. A schema
containing `Sales` and `sales` is therefore internally ambiguous. The normal
single-sheet probe was deterministic across hash seeds, but deliberately
constructed duplicate-case sheet inputs can produce unstable diagnostic ordering
in `_sheet_hint()`.

**Recommendation.** Enforce case-insensitive uniqueness in `WorkbookSchema` and
sort diagnostics by `(name.casefold(), name)`.

### S8 — LOW — Prior resolutions and fuzzy work are unbounded

`resolution.py:170–199` accepts a prior `ResolvedEntity.key` if it exists in the
schema and preferred sheet, without rechecking that the entity text still
matches that column. `resolution.py:274–287` runs `SequenceMatcher` over every
column label with no header-length or column-count cap.

**Recommendation.** Treat prior resolutions as trusted-only when their origin is
explicit; otherwise re-verify through the matching stages. Bound fuzzy inputs or
short-circuit before scoring large pools.

### S9 — LOW — Formula-compatibility reason is declared but unused

`PlanRejectionReason.FORMULA_COMPATIBILITY` is never raised, and
`FormulaConfig.compatibility` / `max_nesting_depth` are not consulted before a
formula-emit/write plan is approved.

**Recommendation.** Either wire a typed compatibility check before Step 7
generates formula text, or remove/defer the unused reason to avoid a misleading
contract.

### S10 — LOW — Diagnostic payload and target canonicalization are incomplete

* `PlanningOutcome.to_error_payload()` omits `traces`, `workbook_hash` and
  `plan_hash`.
* `_check_target_cell()` returns a normalized A1 cell but `validate_plan()`
  discards it, so `$b$2` is accepted and serialized unchanged.

**Recommendation.** Either reject non-canonical targets at the gate, or make the
normalized value part of a validated-plan token. Include provenance fields in
diagnostic payloads where callers need them.

---

## 4. Test-coverage assessment

The suite is broad at the happy-path and policy level, but the adversarial
surface is under-tested. Missing or thin cases include:

* validator: orphan nodes, cross-sheet fields, out-of-grid coordinates, invalid
  scan ranges, bad `schema_version`, inverted/invalid date literals, numeric
  aggregate-reference comparisons, terminal-not-last, write sourced from a
  non-formula emit, `IN`/`NOT_IN` payload shape, `schema_validity_required=False`;
* serialization: `NaN`, mixed keys, forward references, bytes/bytearray payloads,
  `content_hash` vs `plan_fingerprint` semantics;
* planner: `plan_id` content sensitivity, multi-sheet workbooks, sheet-qualified
  and multi-target writes, repeated calls on one instance;
* integration: multi-sheet end-to-end flow, cross-process hash determinism,
  concurrency, and malformed-payload crash resistance;
* architecture: dynamic imports, execution-boundary validation, filesystem reads.

Minimum additions before Step 7: one regression test per confirmed S2/S3 probe,
a cross-process determinism test, a shared-planner concurrency test, and an
execution-boundary guard tied to S1.

---

## 5. Readiness checklist for Step 7 authorization

| Gate | Required before Step 7 |
|---|---|
| Validated-plan hand-off | S1 fixed and covered |
| Validator integrity | S2 fixed with regression tests |
| Typed failure contract | S3 fixed with regression tests |
| Purity/determinism | S4 and S5 fixed; cross-process and concurrency tests added |
| Architecture | S6 guards extended; execution-boundary guard added |
| Coverage | `validation.py` materially above 69.2% line coverage; adversarial cases represented |
| Documentation | Checkpoint F amended with remediation evidence and re-audit result |

Steps 0–5 remain approved and locked. Step 6 should be treated as
**functionally complete but not execution-ready** until the checklist above is
closed.
