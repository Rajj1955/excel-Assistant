# Step 8.1 — Response Correctness and Reliability Hardening

**Scope:** post-approval hardening of Steps 0–8 only. Steps 0–7 remain frozen,
ValidatedPlan-only execution is preserved, and Step 9 (Streamlit UI) was not
started.

**Baseline:** approved Steps 0–8 at `4f0edda`, with 755 passing tests and no
blocking audit finding.

## 1. Why this milestone exists

The independent baseline audit verdict was **PROJECT BASELINE VERIFIED WITH
GAPS**. It did not find a defect that invalidated the approved repository
baseline. It did find defects that made some supported queries unreliable: a
successful response could omit the actual table result, a sort plan could fail
late, a schema query did not surface column metadata, forged plan ids were not
consistently rejected, Excel error cells could diverge between formula masks and
the independent evaluator, and some error responses were not JSON-serializable.

The goal of Step 8.1 was therefore to make the application deliver the correct
result, not merely report that execution succeeded.

---

## 2. Fixes and provenance

| Area | Commit | Change |
|---|---|---|
| Table result delivery | `7405d7c` | Filter/table results are returned in `AssistantResponse.data["execution"]["table"]` and written to the configured workbook table sheet. An unwritten generated formula reports `recalc_state=None`. |
| Plan id forgery | `817b4d8` | `validate_plan()` and `deserialize_plan()` recompute the content-addressed id and reject a plan whose declared id does not match its AST. |
| Excel error parity | `bd5dc2e` | SUMPRODUCT mask leaf comparisons are wrapped in `IFERROR(...,0)`, so Excel error cells are non-matches in both generated criteria and pandas evaluation. |
| Pathological query parsing | `5befa16` | Added `QueryConfig`, `QueryTooComplexError`, length/depth guards, a shallow non-recursive predicate lookahead and `RecursionError` containment in the pipeline. |
| JSON error envelopes | `90c6064` | `ErrorPayload.from_validation_error()` and `_jsonable()` sanitize Pydantic `exc.errors()` and nested `ctx.error` values before `model_dump(mode="json")`. |
| Sorted table plans | `abac85a` | `SortNode` is accepted for evaluated table emissions; scalar formula plans with sorting still fail with a typed unsupported-node error. |
| Failed write recovery | `2f5dbd3` | When backup creation succeeds but atomic replacement fails, the newly created backup is swept and the original source remains untouched. |
| Schema query contract | `b827ac4` | Schema queries now add real `WorkbookSchema` data and a flattened `columns` list to `AssistantResponse.data`. |
| Capability parity guard | `7584d36` | Architecture test asserts that planner, evaluator and generator/table path share the Phase 1 node vocabulary. |
| Strict table JSON | `2fdd9fe` | `pd.NaT` and non-finite floats in table cells normalize to `None`, so `TableResult.model_dump(mode="json")` is strict-JSON serializable. |

No Step 9 module, HTTP endpoint, API execute route or second interpretation path
was added.

---

## 3. Acceptance evidence

| Acceptance criterion | Result | Evidence |
|---|---|---|
| Filter queries return the actual matching rows | **Pass** | End-to-end pipeline tests assert `execution.table.columns`, `rows` and `row_count` against real workbook data. |
| Sort queries return correctly ordered rows | **Pass** | `test_sorted_table_query_returns_rows_in_requested_order` checks response rows and the written table sheet. |
| Schema queries return actual column information | **Pass** | `test_schema_query_returns_actual_column_information` checks sheet, letter, key, header path, inferred type and full schema payload. |
| Forged plan ids rejected on validation and deserialization | **Pass** | Plan validation/serialization tests cover both entry points. |
| Formula/evaluator parity covers real Excel error cells | **Pass** | Paired workbook regression uses a real `#DIV/0!` cell and compares generated criteria semantics with independent evaluation. |
| Long/deep queries produce typed rejections | **Pass** | NLU safety boundary tests assert `QueryTooComplexError`; the pipeline contains any residual `RecursionError` in a typed error envelope. |
| Pipeline error responses serialize to JSON | **Pass** | Validation-error envelope regression calls `model_dump(mode="json")` on the response. |
| Planner and executor agree on supported operations | **Pass** | Architecture guard compares imported/allowed Phase 1 node types across planner, evaluator and formula generator, including `SortNode`. |
| Write failure and recovery tests pass | **Pass** | Writer failure-injection test asserts unchanged source bytes and no leftover backup or dot-temp files. |
| Previous architecture boundaries remain intact | **Pass** | Full architecture suite, including no-direct-NLU, no-raw-plan, no-extra-writer and offline guards, remains green. |
| 755-test baseline preserved with new tests | **Pass** | Current full suite: 773 passed. No baseline test was removed or weakened. |
| Fresh independent audit has no unresolved HIGH finding | **Pass** | Fresh read-only audit verdict: `PASS WITH NON-BLOCKING FINDINGS`; no unresolved HIGH finding. See section 6. |

---

## 4. Verification

Documented environment and command:

```powershell
$env:PYTHONIOENCODING='utf-8'; ..\.venv\Scripts\python.exe -B -m pytest -q -p no:cacheprovider -o addopts=""
```

Run from `excell/backend`. The command pins interpreter flags and disables
cache/write side effects for reproducibility. Portable macOS/Linux equivalent:

```bash
PYTHONIOENCODING=utf-8 ../.venv/bin/python -B -m pytest -q -p no:cacheprovider -o addopts=""
```

```text
Targeted Step 8 suite: 24 passed
Full backend suite:    773 passed
Failures:              0
Errors:                0
```

`pytest-cov` and `coverage` are not installed in this environment, so no
coverage percentage is asserted here.

---

## 5. Operational notes

* Environment variables `EXCEL_ASSISTANT_QUERY_MAX_CHARS` (default `8192`) and
  `EXCEL_ASSISTANT_QUERY_MAX_PARSE_DEPTH` (default `250`) control the new input
  bounds. They are documented in `README.md` and `config.py`.
* Commands and examples in `README.md` now include PowerShell and POSIX shells.
  Python APIs remain path-separator agnostic.
* Historical Step 7 and Step 8 audit reports remain unchanged as records; their
  superseded caveats are cross-referenced from those files and from
  `ARCHITECTURE.md` and `DECISIONS.md` D-056.

---

## 6. Fresh independent audit

**Audit date:** 2026-11-24

**Verdict:** **PASS WITH NON-BLOCKING FINDINGS.**

**Unresolved HIGH findings:** **none.** All twelve acceptance criteria passed in
the fresh read-only audit. The audit verified source and diffs, architecture and
test guards, targeted suites, the full suite, and adversarial runtime probes in
OS temp. It also re-ran the approved baseline at `4f0edda` from a temp archive:
755 passed, with zero removed tests and 17 added tests at that point.

The auditor confirmed:

* no Step 9 module, Streamlit application, HTTP endpoint or API execute route;
* no second interpretation path or raw/unproven plan admission;
* offline defaults and no network access during normal queries;
* all 36 architecture guards pass;
* historical Step 7/8 caveats are explicitly marked as superseded;
* no repository file was modified by the audit.

### Findings and dispositions

| Severity | Finding | Disposition |
|---|---|---|
| MEDIUM | `sum salary sorted by region` can plan an aggregate `VALUE` emit sourced from a `SortNode`. The validator issues a `ValidatedPlan`, but execution rejects the shape late because a sort node produces a frame, not a scalar. | **Accepted as an inherited, non-blocking limitation.** The audit confirmed it exists at the approved baseline `4f0edda` and is not a Step 8.1 regression. Closing it would require planner/validator semantic changes in frozen Steps 0–7, so it is deliberately deferred. The new capability guard passes at the documented Phase 1 node-vocabulary scope, which is the Step 8.1 acceptance criterion. |
| LOW | Table cell conversion emitted `"NaT"` for missing dates and non-standard `Infinity` for non-finite floats. | **Closed by `2fdd9fe`.** `pd.NaT`, `+inf`, `-inf` and `NaN` now normalize to `None`. The auditor re-probed strict JSON with `json.dumps(..., allow_nan=False)` and confirmed a blank date row serializes as `null`. |
| LOW | The audit section of this document was intentionally left pending because the auditor was forbidden from editing docs. | **Closed by this record.** |

### Follow-up verification

After the LOW finding was closed, the same independent auditor performed a
read-only follow-up at HEAD `2fdd9fe`:

```text
Targeted executor unit suite: 8 passed
Architecture suite:           36 passed
Full backend suite:           773 passed
New HIGH findings:            0
New MEDIUM findings:          0
Repository edits by auditor:  none
```

The final state therefore remains **PASS WITH NON-BLOCKING FINDINGS**, with no
unresolved HIGH finding and one explicitly accepted inherited MEDIUM limitation.
