# Fidelity Limitations

This document states precisely what the backend can and cannot preserve, and
what it promises about correctness. It is user-facing: the same facts appear in
the preflight `FidelityReport` before any write.

---

## 1. What is guaranteed

For Phase 1 operations the backend guarantees:

1. Generated formulas are constrained to known Excel functions with checked
   arity and pass structural lint. Lint is not full Excel grammar validation and
   does not establish calculation correctness.
2. The independent pandas computation covers the supported operation shapes, and
   its result is reported alongside the formula. Semantics that cannot be paired
   are rejected with typed errors.
3. The natural-language answer describes the independently computed value.
4. The source workbook is never modified unless the user explicitly selects an
   in-place write policy.
5. An audit entry records the query, plan id, plan hash, source workbook hash,
   paths, formula, independent value and warnings.

"Guaranteed" never means "Excel calculated this". See §3.

---

## 2. What `openpyxl` cannot preserve

`openpyxl` reads and writes the OOXML parts it models. On a load → save cycle,
the following parts are **at risk** (they may be dropped or degraded):

| Feature | OOXML part(s) | Effect of a save |
|---|---|---|
| Charts | `xl/charts/*` | Chart objects are lost unless re-created |
| VBA macros | `xl/vbaProject.bin` | Preserved only with `keep_vba=True` and an `.xlsm` output |
| PivotTables / caches | `xl/pivotCache/*`, `xl/pivotTables/*` | Pivot definitions and caches are lost |
| Slicers / timelines | `xl/slicers/*`, `xl/timelines/*` | Lost |
| External links | `xl/externalLinks/*` | Lost or broken |
| Digital signatures | `xl/signatures/*` | Invalidated by any modification |
| Drawings / images | `xl/drawings/*`, `xl/media/*` | Typically lost |
| ActiveX controls | `xl/activeX/*` | Typically lost |
| Comments / threaded comments | `xl/comments*` | May be lost depending on version |
| Conditional formatting | `xl/worksheets/*` | Usually preserved, extensions may not be |
| Data validation | `xl/worksheets/*` | Usually preserved |
| Defined names | `xl/workbook.xml` | Preserved, but references to removed parts break |

The preflight scan reports which of these parts exist **before** generation.
Findings are informational: they tell the user what may not survive, and the
`copy_only` default ensures the original file is untouched.

**Practical guidance.** For workbooks with charts, pivots, macros or
signatures, keep the original as the system of record and treat the generated
`_assistant` copy as an analysis artefact.

**Phase 3 chart note.** Static `BAR`, `COLUMN`, `LINE`, `PIE`, `DOUGHNUT` and
`AREA` charts requested at phase 3 or later are re-created from cached values in
a deterministic helper worksheet. They are snapshots: later edits to the source
workbook do not update them. Existing charts on original sheets are still
subject to the load/save risk above. A prior helper is replaced only when its
provenance property, in-sheet marker and header row identify it as generated,
and the replacement reports `chart-sheet-replaced`; a genuine worksheet that
happens to use the helper name is preserved and the write fails safely.

---

## 3. The backend does not calculate formulas

`openpyxl` writes formula strings; it does not evaluate them. Consequences:

* A cell written as `=SUMIFS(...)` has **no cached value** until Excel opens
  and recalculates it.
* The backend sets `workbook.calculation.fullCalcOnLoad = True` so Excel
  recalculates on open.
* The value shown to the user comes from the **independent pandas
  computation**, tagged `engine = "pandas-independent"`.
* `ExecutionResult.recalc_state` is always `pending` for written formulas. It
  is never reported as computed by Excel.

The validation stage re-lints the formula, checks an optional expected value
against the configured tolerance, and records evaluation provenance. It does
not structurally compare the formula against the plan and does not, and cannot,
compare against Excel's engine.

---

## 4. Uncached formula cells in the source

Reading a workbook with `data_only=True` returns `None` for formula cells that
have never been calculated and cached. This is **not** the same as an empty
cell.

* A `None` from a formula cell is never coerced to `0`.
* The `SourceIntegrityReport` lists affected sheet/cell/formula triples.
* The user is asked to choose: re-save the workbook in Excel (to populate
  caches), proceed treating those cells as blank, or abort.
* Proceeding is recorded in the audit trail and the result warnings.

---

## 5. Multi-row, merged and empty headers

Merged header cells are filled forward when `fill_forward_merged=True`. The
resulting `header_path` is preserved, and `is_merged` /
`fill_forward_applied` record what happened. Limitations:

* Fill-forward is only applied within the configured header rows. A merge
  anchored above the header is explained; disabling fill-forward is explicit,
  never silent.
* Header depth is configured, not inferred from formatting. Advanced
  reconstruction heuristics (e.g. inferring header depth from formatting) are
  deliberately deferred; the contract supports adding them.
* Empty headers stay empty. The column is addressable by letter and flagged;
  duplicate normalized headers remain separate candidates. Neither is repaired
  by guessing. Repeated header levels are preserved unless merge fill-forward
  proves they are the same merged value.
* Hidden and very-hidden worksheets are included in the schema with an
  informational warning. Chart sheets have no cell grid and are skipped; one
  that openpyxl cannot parse produces a typed `WorkbookStructureError`.
* Multiple disjoint tables on one worksheet are not auto-detected; the schema
  describes the table at the configured header rows.
* Blank rows/columns are reported but preserved. Schema extraction never
  truncates data to make the used rectangle smaller, so cells carrying only
  formatting can increase scan time.

---

## 6. Dates, times and locale

* Excel stores dates as serial numbers; pandas reads them as
  `datetime64[ns]`. Boundary cases around 1900-02-29 (the Excel leap-year bug)
  are not reproduced.
* Text dates that Excel has not converted remain text. The backend reports the
  detected column type and warns when a numeric aggregation targets a column
  with mixed or textual dates.
* Formula separators follow the modern profile (comma). Locale-specific
  separators (`;`) are not emitted; Excel translates on entry in most locales,
  but this is not guaranteed for every configuration.

---

## 7. Floating point and validation tolerances

Independent comparison uses `rtol = 1e-6` and `atol = 1e-9` by default
(configurable). Values that differ within tolerance are treated as equal;
differences beyond tolerance fail validation with both values reported.

Floating-point summation order differs between pandas and Excel, so exact
bit-for-bit equality is not expected even for correct formulas.

---

## 8. Encoding, formulas and injection

* Text beginning with `=`, `+`, `-`, `@`, a tab or a carriage return is written
  as text, never as a formula. This prevents formula injection from workbook
  content or user input.
* Formula strings are required to start with `=` and are linted before writing.
* In the legacy compatibility profile, mask formulas that use nested `IFERROR`
  inside `SUMPRODUCT` are written as single-cell array formulas. This preserves
  elementwise evaluation in older Excel and makes the stored formula evaluate
  the same through `.Formula` and `.Formula2` entry views. Modern formulas and
  exact lookup guards are unchanged.
* Control characters that Excel rejects are stripped from generated text and
  the removal is recorded.

---

## 9. File formats

| Input | Behaviour |
|---|---|
| `.xlsx` | Fully supported |
| `.xlsm` | Supported; schema extraction is read-only without the VBA blob, and the write layer uses `keep_vba=True` with `.xlsm` output |
| `.xls` | Rejected with `UnsupportedWorkbookFormatError` |
| `.xlsb` / other | Rejected with `UnsupportedWorkbookFormatError` |
| Password-protected | Rejected with `PasswordProtectedWorkbookError` |
| Corrupt / truncated | Rejected with `CorruptWorkbookError` |
| Chart sheet | Skipped as not-a-worksheet; if openpyxl cannot parse it, `WorkbookStructureError` |
| Open in Excel (locked) | In-place write fails with `WorkbookLockedError`; copy write still works where the OS permits reading |

---

## 10. Out of scope

The following are explicitly out of scope and produce structured unsupported
responses rather than degraded behaviour:

* Native PivotTables, slicers, timelines and pivot refresh (Phase 4 emits
  static summary tables plus a `PivotRecipe`).
* Chart creation before Phase 3, unsupported chart types (`SCATTER` and bubble;
  `PIE`, `DOUGHNUT` and `AREA` are supported under Phase 3 constraints), combo
  charts, secondary axes and chart sheets.
* Approximate and table-returning lookups remain unsupported.
* Any LLM call, cloud service or network request.
* Recalculation of the workbook by the backend.
* Preserving digital signatures across a write.

Exact cross-sheet joins are supported only as `INNER`/`LEFT` evaluator-produced
tables. They generate no Excel formula and are written through the table writer,
so join parity is defined against cached worksheet values rather than a generated
formula: text keys are case-insensitive literal matches (`*`, `?` and `~` are not
wildcards), numeric/date/boolean keys retain their type, and blank or error keys
never match. Numeric key identity preserves exact integer values instead of
coercing them through `float`, although workbook values already beyond Excel's
numeric precision cannot be recovered from the cached view. No Excel COM formula
comparison applies to joins because join plans intentionally emit tables instead
of formulas.
