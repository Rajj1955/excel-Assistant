# Step 7 — Independent Readiness Audit (Checkpoint G)

> **Historical record.** This was the original `NOT READY` audit. Its blockers
> were remediated and approved in
> [`STEP7_READINESS_RE_AUDIT.md`](STEP7_READINESS_RE_AUDIT.md). Its later
> non-blocking caveats about `SortNode` and failed-replacement backup cleanup
> were superseded by Step 8.1 hardening in
> [`STEP8_1_HARDENING.md`](STEP8_1_HARDENING.md).

## Verdict

**NOT READY**

Step 7 is not ready for release or for a Step 8 hand-off. The implementation has
real, tested components and several boundary guarantees are sound, but the audit
found three blocking defects:

1. **Stale workbook protection is absent.** A plan built against one workbook
   hash executes successfully after the workbook bytes change, and can be
   applied to a different workbook. This is an explicit Checkpoint G requirement.
2. **Normal planner-generated aggregate formulas omit the last data row** while
   the independent evaluator includes it. The formula and reported value are
   therefore not describing the same data range.
3. **The validated-plan token can be minted publicly without validation.**
   `ValidatedPlan.issue()` / `issue_validated_plan()` can wrap plans that
   `validate_plan()` rejects, weakening the "genuine token" invariant.

Because a blocking defect was found, remediation was **not** attempted during
this audit. Approval is required before any code change.

---

## Audit scope and constraints

- Read-only review of the existing Step 7 implementation and its tests.
- No implementation, test, configuration or pre-existing documentation file was
  modified.
- All runtime probes wrote only to the approved OS temp directory.
- Coverage was measured with a temporary stdlib `trace` harness outside the
  repository. `pytest-cov` and `coverage` are not installed in this environment.
- This report is the only repository file added by the audit.

---

## 1. Verified architecture boundaries

### Admission gate

Every public plan-accepting execution entry point calls the admission gate
before reading the AST:

| Module | Entry points | Evidence |
|---|---|---|
| `execution/executor.py` | `execute_validated_plan`, `execute_validated_plan_detailed`, `execute_validated_plan_from_path`, `execute_planned_outcome`, `preflight_validated_plan` | `executor.py:74`, `:112`, `:227`, `:251`, `:273` |
| `execution/evaluator.py` | `evaluate_plan`, `evaluate_plan_from_path` | `evaluator.py:110`, `:208` |
| `formula/generator.py` | `generate_formula` | `generator.py:914` |

This is also enforced structurally by
`tests/architecture/test_execution_step7_boundaries.py:67-95`.

### Raw and look-alike rejection

Probe results:

```text
raw_operation_plan_rejected    True PlanningError:planning_error
dict_rejected                  True PlanningError:planning_error
look_alike_rejected            True PlanningError:planning_error
direct_construction_rejected   True TypeError
plan_id_matches_hash_prefix:   True
content_hash_matches_plan_hash: True
```

`require_validated_plan()` uses an exact `isinstance` check at
`schemas/planning.py:307-323`. `deserialize_plan()` revalidates before issuing a
token (`planning/serialization.py:125-171`). The token's immutable fields and
private issuer sentinel are defined at `schemas/planning.py:64-122`.

### No NLU dependency in execution

No execution module imports `excel_assistant.nlu`. The only textual match in
`execution/` is a docstring reference in `execution/__init__.py:4`. The
architecture guards at `tests/architecture/test_import_guards.py:86-99` and
`tests/architecture/test_execution_step7_boundaries.py:43-64` pass.

`execution/evaluator.py:30` imports `excel_assistant.schemas.nlu`, which is a
frozen contract module and not the NLU implementation package.

### Phase and operation restrictions

- Future node kinds remain blocked by `NODE_PHASE` / `validate_phase()`
  (`schemas/plan.py:62-73`, `:491-501`) and by the explicit unsupported set in
  `planning/validation.py:48-51`, `:471-480`.
- Mixed supported/unsupported plans are rejected before execution because all
  nodes are scanned first (`schemas/plan.py:494-500`).
- Forged or manually issued unsupported-node tokens still fail downstream with
  typed errors in the generator (`formula/generator.py:113-119`, `:534-541`)
  and evaluator (`execution/evaluator.py:176-180`), before the single write call
  at `executor.py:166`. No partial write was observed in those probes.

Caveat: `SortNode` is a Phase 1 node and can be emitted by the planner
(`planning/planner.py:332-335`), but the formula generator rejects it. This
produces a late, typed execution failure rather than an unsafe write. It is a
coverage/completeness gap, not a boundary breach.

---

## 2. Formula correctness findings

### Mapping surface audited

The generator implements mappings for:

- `SUM`, `AVERAGE`, `COUNT`, `MIN`, `MAX`
- unfiltered column ranges
- `AND`-only filters via `SUMIFS`, `AVERAGEIFS`, `COUNTIFS`, `MINIFS`, `MAXIFS`
- `BETWEEN`, `IN`, `NOT_IN`, nested `AND`/`OR`, negated groups
- `SUMPRODUCT` masks for `OR` and negated groups for `SUM`/`AVERAGE`/`COUNT`
- typed rejection for `MIN`/`MAX` with `OR`/negation under legacy compatibility
- scalar and membership comparison operators
- `ScanNode.cell_range`, derived ranges, sheet quoting and field-to-column lookup
- numeric/bool/text/date literal formatting
- reference-node values supplied by the evaluator/executor

Evidence: `formula/generator.py:87-111`, `:139-212`, `:657-676`, `:678-709`,
`:711-771`, `:803-877`, `:936-1009`, `:1019-1045`.

Registry name and arity checks are real: `registry.require()` and
`validate_call()` are invoked for every emitted call at
`formula/generator.py:393-396`. Bundled arities were checked against
`backend/data/excel_functions.json`.

### Determinism and lint

Repeated `generate_formula()` calls produced identical strings. The emitter
uses ordered tuples, sorted columns and stable deduplication; it has no
time/random state.

`lint_formula()` (`formula/generator.py:462-493`) enforces:

- leading `=`
- control-character rejection
- balanced parentheses and `FormulaConfig.max_nesting_depth`
- function name and arity via the registry
- A1 reference shape and grid bounds via `openpyxl.range_boundaries`

Tests at `tests/unit/test_formula_generation.py:647-716` cover these checks.

### Blocking B1 — derived range omits the last data row

`SheetMeta.row_count` is the number of data rows (`schemas/workbook.py:163-169`).
The generator computes:

```python
start_row = header.start_row + header.row_count  # generator.py:679
end_row = self.sheet.row_count                    # generator.py:680
```

The evaluator correctly uses
`range(data_start, data_start + row_count)` (`evaluator.py:271-288`). The
planner normally leaves `cell_range` unset (`planning/planner.py:301`), so this
affects the ordinary planner path.

Direct probe with four salary values `100, 70, 50, 90`:

```text
row_count 4
formula =SUM('Employees'!A2:A4)
evaluator_value 310.0
```

Excel would calculate `220` for `A2:A4`; the independent value is `310`. The
`ValidationReport` pairs these together anyway. This blocks any claim of
formula/value parity.

### High-severity B2 — explicit ranges including headers diverge

The generator uses `scan.cell_range` verbatim (`generator.py:659-676`), while
the evaluator clips rows that overlap configured headers and emits a warning
(`evaluator.py:279-284`). With `cell_range="A1:B4"`, the formula includes the
header row as data while the evaluator does not. Numeric `SUM` can coincide
with a text header, but `COUNT` and criteria formulas do not.

### High-severity B3 — formula/evaluator semantic divergence

| Case | Formula behavior | Evaluator behavior |
|---|---|---|
| `COUNT` with text/blank/error cells | Excel `COUNT` counts numbers only; field-less `COUNTIFS` ignores the aggregate field | `series.notna().sum()` counts text/errors; field-less count uses frame rows (`evaluator.py:407`, `:411-412`) |
| `OR-AVERAGE` with matched blanks | `SUMPRODUCT(mask*values)/SUMPRODUCT(mask*1)` includes blank rows in denominator (`generator.py:1001-1008`) | `.dropna()` mean excludes blanks (`evaluator.py:418-424`) |
| `NEQ` / `NOT_IN` with blanks | Excel `<>x` includes blank cells | `series.notna()` excludes blanks (`evaluator.py:588-591`, `:694`) |
| Text case/wildcards/operator-like text | IFS criteria are case-insensitive and wildcard-aware; mask `=` is literal (`generator.py:188-212`) | pandas comparisons are case-sensitive and literal (`evaluator.py:693-720`) |
| Duplicate `IN` values | Repeated IFS calls double-count (`generator.py:817-821`) | `series.isin()` matches once (`evaluator.py:696-698`) |
| Numeric `EQ`/`NEQ`/`IN`/`NOT_IN` | Exact Excel comparison strings | `np.isclose(rtol=1e-6, atol=1e-9)` (`evaluator.py:594-649`) |
| ISO date criteria | Raw ISO text emitted as criterion | ISO parsed to `datetime` (`evaluator.py:358-368`); no Excel serial/`DATE()` conversion |
| NaN/error reference values | Generator rejects as `invalid-reference-value` (`generator.py:761-771`) | Evaluator propagates error or produces an all-False mask (`evaluator.py:548-569`) |

### Syntax validation is not calculation correctness

`lint_formula()` does not parse the full Excel grammar. Probes showed it
accepts malformed strings such as `=SUM(A1:A2:A3)`, `=SUM(A1 A2)`, `=1+`,
`=SUM(A1),` and `=SUM(A1;)`. Generated formulas are constrained enough to
avoid most of these forms, but the documentation claim that formulas are
"syntactically valid" is stronger than the implementation.

`build_validation_report()` re-lints the formula and checks an optional expected
value (`executor.py:285-327`); it does not compare Excel semantics with the
independent value. `ValidationReport.passed=True` therefore does not establish
calculation correctness. `docs/FIDELITY_LIMITATIONS.md:70-72` similarly claims
a structural comparison against the plan that the code does not perform.

---

## 3. Independent evaluation findings

The evaluator is genuinely independent:

- It does not import or call the formula generator or linter.
- It builds a pandas frame from cached worksheet values
  (`evaluator.py:257-326`).
- It computes aggregates and masks with pandas/numpy
  (`evaluator.py:336-355`, `:400-432`, `:496-720`).
- Values are tagged `engine="pandas-independent"` in `schemas/execution.py:47`.
- It distinguishes numbers, `NaN` and Excel errors and supports configured
  `rtol`/`atol`.

Unsupported operations raise typed `ExecutionError` in the generator, though
the evaluator itself implements more shapes (`SortNode`, multiple filters)
than the generator supports. This creates the late-failure split noted above.

The evaluator's null/error handling is internally tested, but the semantic
mismatches in section 2 mean it cannot yet be used as proof that the written
Excel formula will produce the reported value.

---

## 4. Workbook integrity and write safety findings

Verified:

- `WritePolicy.COPY_ONLY` is the default (`config.py:112-120`, `:368-372`;
  `schemas/execution.py:181`, `:197`).
- Copy-only writes leave source SHA-256 unchanged
  (`tests/unit/test_execution_writer.py:62-95`; independent probe).
- In-place-with-backup creates a timestamped backup before atomic same-volume
  replacement (`writer.py:168-174`, `:350-363`, `:381-425`).
- Temporary files use `tempfile.mkstemp()` in the destination directory and
  are removed in `finally` when replacement does not complete
  (`writer.py:185-191`, `:350-363`).
- Locked files, permission errors, invalid paths/formats and corrupt workbooks
  produce typed errors (`source.py:34`, `:75-118`, `:121-167`;
  `writer.py:194-223`, `:369-397`, `:400-415`).
- Validation failures abort before the single write call
  (`executor.py:140-153`) and produce `ExecutionResult(FAILED)` with no output
  path (`executor.py:193-211`; `tests/unit/test_execution_executor.py:161-179`).
- `.xlsm` sources are written with `keep_vba=True` and a `.xlsm` output
  (`writer.py:115`, `:147`, `:210-218`); an injected `xl/vbaProject.bin` was
  preserved in a copy-only probe.

Failure-injection probes confirmed typed errors and no leftover dot-temp files
for `workbook.save()` failure, `os.replace()` failure and disabled backup
configuration.

Non-blocking risks:

- If backup creation succeeds but replacement fails, the backup remains. This
  is safe but un-swept.
- A process kill between `mkstemp()` and `os.replace()` can leave a dot-prefixed
  temp file; no startup cleanup exists.
- An existing copy-only destination is overwritten without backup.
- A library caller can pass an explicit `.xlsx` output path for an `.xlsm`
  source; the writer validates the destination suffix but not source/extension
  agreement. The executor does not expose `output_path`.
- The VBA fidelity warning says VBA is not preserved even though the writer
  does preserve the VBA blob for `.xlsm`.

---

## 5. Stale-plan protection findings

### Blocking gap

Fingerprints exist but are never enforced by execution.

Evidence:

- `WorkbookSchema.workbook_id` / `workbook_hash`:
  `schemas/workbook.py:199-205`; populated at `workbook/extraction.py:728-736`.
- `WorkbookSource.sha256` / `workbook_id`: `workbook/source.py:45`, `:52-56`,
  `:218`, `:237-245`.
- `ValidatedPlan.issue()` records all four fingerprints:
  `schemas/planning.py:124-162`.
- `require_validated_plan()` checks only type:
  `schemas/planning.py:307-323`.
- The executor never compares `plan.workbook_hash`, `schema.workbook_hash`,
  `source.sha256`, `workbook_id`, `schema_fingerprint` or
  `config_fingerprint`: `executor.py:112-126`.
- `AuditEntry` has no workbook hash field: `schemas/execution.py:169-184`.
- The writer reopens the source and computes a hash internally but does not
  compare it with the plan/schema/audit: `writer.py:113-115`, `:147`.

### Direct probe

```text
planning_schema_workbook_hash:  062410039503cf2a083b64b58d5bcff0d9a2c4cd9b9fa6364f1b178a58ce6942
planning_source_sha256:          062410039503cf2a083b64b58d5bcff0d9a2c4cd9b9fa6364f1b178a58ce6942
validated_plan_workbook_hash:    062410039503cf2a083b64b58d5bcff0d9a2c4cd9b9fa6364f1b178a58ce6942
modified_source_sha256:          a90901c0a4759d9ad14465e6be59a4cac3030cc4964f0511b378c8ac78f68e66
hash_changed_before_write:       True
execution_status:                ok
execution_errors:                ()
output_written:                  True
STALE_REJECTED:                  False
```

Independent write-safety probes also reproduced:

1. A plan/schema from workbook A executing successfully against workbook B.
2. An intra-execution TOCTOU case: the workbook was mutated after preflight
   but before the writer reloaded it. The result reported `OK`, the independent
   value came from the old data, and the output workbook contained the new data
   with a stale formula.

This directly violates the requested stale-plan rejection property.

---

## 6. Configuration and error contract findings

Verified:

- `FormulaConfig.compatibility` is defined and env-wired through
  `EXCEL_ASSISTANT_FORMULA_COMPAT` (`config.py:123-129`, `:373-379`).
- `FormulaCompatibility.LEGACY` / `MODERN` is defined at `enums.py:32-36`.
- Modern-only functions such as `MINIFS` / `MAXIFS` are rejected for legacy
  profiles (`formula/generator.py:64-77`, `:880-896`).
- `PlanRejectionReason.FORMULA_COMPATIBILITY` is wrapped into
  `details["reason"]` and the explanation
  (`formula/generator.py:883-895`, `:1011-1045`).
- Typed `ExcelAssistantError` subclasses are converted to
  `ExecutionResult(FAILED)` at `executor.py:193-211`. There are no broad
  `except Exception` handlers in execution/formula code.

Gaps:

1. **Public token minting bypasses validation.** `ValidatedPlan.issue()`
   (`schemas/planning.py:124-162`) and `issue_validated_plan()`
   (`:274-282`, exported in `schemas/__init__.py:9,20`) can issue a token for a
   plan that `validate_plan()` rejects. A `LookupNode` token was successfully
   minted in a probe. This contradicts the documented "validate_plan() is the
   only legitimate issuer" invariant.
2. **Compatibility error codes differ by path.** Legacy `MINIFS`/`MAXIFS`
   rejection yields `code="formula-compatibility"`, while the MIN/MAX+OR
   rejection only puts the reason in details and yields
   `code="formula_validation_error"` (`formula/generator.py:986-993`).
3. **Inconclusive expected-value checks pass silently.**
   `_compare_expected()` returns `True` with only a note for non-numeric or
   non-finite values (`executor.py:330-359`), so a workbook can be written with
   `passed=True` even though no comparison occurred.
4. **Untyped hand-crafted edge.** `planning/validation.py:468,471` can raise
   raw `AttributeError` / `ValueError` for `OperationPlan.model_construct()`
   payloads with malformed node values. Normal pydantic construction prevents
   this, but it is not a fully typed boundary for adversarial callers.
5. The `EXCEL_ASSISTANT_FORMULA_COMPAT` env override is implemented but not
   covered in `tests/unit/test_config.py`.

---

## 7. Test results

All tests below actually ran in the audit environment.

| Gate | Scope | Result |
|---|---|---|
| Step 7 unit tests | `test_formula_generation.py`, `test_execution_evaluator.py`, `test_execution_preflight.py`, `test_execution_writer.py`, `test_execution_executor.py` | **101 passed**, 0 failed, 0 skipped in 3.23s |
| Step 7 integration | No dedicated Step 7 integration file exists; all `tests/integration` were run | **100 passed**, 0 failed, 0 skipped in 16.10s |
| Architecture-boundary tests | all `tests/architecture` | **30 passed**, 0 failed, 0 skipped in 10.21s |
| Adversarial boundary suite | planning hardening, validation edges, planning schemas, Step 7 boundary, planning/execution boundary, import guards, NLU safety boundaries | **64 passed**, 0 failed, 0 skipped in 0.48s |
| Targeted Step 7 + boundary coverage run | Step 7 units plus `test_execution_step7_boundaries.py` | **106 passed**, 0 failed, 0 skipped in 15.41s |
| Full backend suite | all tests | **700 passed**, 0 failed, 0 skipped in 29.91s |

Corroborating independent-auditor focused runs:

- Boundary/config auditor: 10 passed.
- Formula/evaluator auditor: 100 passed.
- Write-safety auditor: 26 passed.

No test was reported as passing unless it ran. The passing suites do not cover
the blocking defects above; the stale-workbook and formula-range probes do.

### Coverage

`pytest-cov` / `coverage` are not installed. Stdlib `trace` line coverage from
the 106-test targeted Step 7 + boundary run:

| Module | Covered lines | Coverage |
|---|---:|---:|
| `execution/executor.py` | 257 / 280 | 91.8% |
| `execution/evaluator.py` | 371 / 539 | 68.8% |
| `execution/preflight.py` | 102 / 121 | 84.3% |
| `execution/writer.py` | 209 / 318 | 65.7% |
| `formula/generator.py` | 599 / 771 | 77.7% |
| `execution/__init__.py` | not captured | n/a |

`execution/__init__.py` uses lazy exports and produced no cover file in the
stdlib harness. Branch coverage was not measured. A separate full-suite
coverage percentage was not produced because neither coverage plugin is
installed; the full suite was executed and passed.

---

## 8. Blocking issues

### BLK-1 — Stale workbook protection is not implemented

A validated plan can be applied after workbook bytes change, to a different
workbook, or to a workbook mutated mid-execution. Execution reports `OK` while
formula ranges and independent values refer to stale data. This is an explicit
Checkpoint G requirement and must be fixed before release.

### BLK-2 — Generated formulas and independent values do not cover the same data

On the ordinary planner path, derived formulas omit the final data row
(`generator.py:679-680`) while the evaluator includes it. Multiple additional
semantic divergences (COUNT, blanks, OR-AVERAGE, text criteria, duplicate IN,
numeric tolerance, dates, references) prevent treating `ValidationReport.passed`
as formula/value parity.

### BLK-3 — Validation provenance is not enforced by the token

`issue_validated_plan()` can mint a `ValidatedPlan` for a plan that
`validate_plan()` rejects. The token currently proves type identity, not that
the independent validator issued it. This contradicts the Step 6 decision that
`validate_plan()` is the sole legitimate issuer.

---

## 9. Non-blocking risks and recommended improvements

### Non-blocking risks

- Compatibility error codes are inconsistent between two rejection paths.
- Inconclusive expected-value comparisons do not fail the result.
- Formula lint accepts some malformed grammar outside the generator's own
  constrained output.
- `SortNode` is planner-supported but generator-unsupported, causing late typed
  failures.
- Orphan temp files after process termination; backup remains after failed
  replacement.
- Existing copy-only destinations are overwritten without backup.
- Explicit output paths can mismatch source extension/macro type.
- VBA fidelity warning wording is imprecise.
- Env override and malformed `model_construct()` paths lack regression tests.
- `README.md`, `docs/CHECKPOINT_G.md` and `docs/FIDELITY_LIMITATIONS.md`
  currently overstate formula correctness and syntax-validation guarantees.

### Recommended improvements

1. Add typed stale-workbook detection at admission, compare
   `plan.workbook_hash`, `schema.workbook_hash`, `source.sha256`, `workbook_id`,
   `schema_fingerprint` and `config_fingerprint`, and repeat the byte check in
   the writer against the bytes actually written.
2. Fix the derived data-range end row and add paired formula-generation plus
   evaluator tests on real workbooks for every supported aggregate/filter
   shape, including mixed types, blanks, case, wildcards, duplicate IN, dates
   and error cells.
3. Align formula and evaluator semantics explicitly, or reject unsupported
   semantics at generation time rather than emitting a formula that will
   calculate differently.
4. Close or make private the public token-issuance helper so only
   `validate_plan()` / `deserialize_plan()` can mint tokens.
5. Normalize error codes for all `FORMULA_COMPATIBILITY` paths and fail on an
   expected-value comparison that cannot be performed.
6. Add regression tests for stale/identity/TOCTOU rejection, writer fault
   injection, env override, malformed `model_construct()` payloads and error
   code parity.
7. Correct documentation claims to distinguish linted formula syntax,
   independent pandas values, Excel recalculation state and actual Excel
   calculation results.

---

## 10. Final verdict

**NOT READY**

The read-only audit found blocking defects in stale-workbook protection,
formula/data-range correctness and token-issuance provenance. No remediation was
performed. Approval is required before changes are made.
