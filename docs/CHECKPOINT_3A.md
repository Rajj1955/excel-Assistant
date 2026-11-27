# Checkpoint 3A — Deterministic static charts (Phase 3, part A)

**Status.** Historical checkpoint record. This document describes the original
3A slice and is superseded by Phase 3B for current chart scope: `PIE`,
`DOUGHNUT` and `AREA` are also supported, while `SCATTER` and bubble remain
unsupported. No Phase 1/2 behavior is changed. All support and scope statements
below describe historical Phase 3A behavior only.

**Scope.** `BAR`, `COLUMN` and `LINE` charts only in this checkpoint, from one
category field and one or more numeric value fields on one scanned worksheet.
An optional title is honoured; axis titles are derived deterministically from
the resolved headers.
Chart data and the helper worksheet are evaluated from cached workbook values
only. Chart metadata is returned in `ExecutionResult`.

**Out of scope.** `PIE`, `DOUGHNUT`, `SCATTER`, `AREA`, combo charts, secondary
axes, advanced themes, chart sheets, native PivotTables, slicers, timelines,
lookup/join changes, evaluator/formula semantic changes, legacy array-formula
changes and unrelated refactoring. Phase 4 static pivots remain deferred.

---

## 1. Implementation checkpoints

| Checkpoint | Delivered |
|---|---|
| 1 | Chart evidence vocabulary: `ChartKind`, `ChartSpec`, `NLUResult.chart`, pure `parse_chart_evidence()`, `CREATE_CHART` rules wiring, 11 tests |
| 2 | Chart parameter sufficiency, planner `_build_chart_plan()`, warning mapping, 15 planner tests |
| 3 | Validator admission at phase ≥ 3, `ChartData`/`ChartSeries` contracts, deterministic cached-value chart evaluation, 4 validation + 4 evaluation tests |
| 4 | Configurable helper sheet/anchor, writer-only chart materialisation, 4 writer tests |
| 5 | Executor branch away from formula generation, `ChartArtifact` in `ExecutionResult`, end-to-end pipeline tests |
| 6 | This documentation and architecture record; final independent audit |

Every checkpoint preserved the frozen Phase 1/2 paths: plans still arrive only
as `ValidatedPlan` tokens, writers remain the sole workbook mutators,
`copy_only` and backups are unchanged, and fidelity warnings still flow through
the response.

---

## 2. Natural-language evidence

`schemas/nlu.py` adds first-class chart evidence authored by the rules layer.
The support list below is historical Phase 3A scope only:

* `ChartKind` — historical Phase 3A support was `bar`, `column`, `line`;
  `pie`, `scatter`, `area` and `doughnut` were recognised but unsupported
  (rejected explicitly, never silently mapped to a supported type).
* `ChartSpec(chart_type, category, values, title)` — deterministic evidence,
  never semantic output.
* `NLUResult.chart` — optional chart evidence.

`nlu/charts.py` implements `parse_chart_evidence()` as a pure function. It
recognises chart-type wording, `by`/`per`/`grouped by` category phrasing,
`of`/`for` value phrasing and quoted titles. Quoted title casing is preserved
through `preprocessed.original_text(...)`. Ambiguous, missing or unsupported
evidence is withheld, never guessed, with stable warnings:

| Warning prefix | Meaning |
|---|---|
| `ambiguous-chart-evidence:` | Conflicting or repeated chart clauses |
| `missing-chart-type:` | No supported chart type detected |
| `unsupported-chart-type:` | Recognised but out-of-scope chart type |
| `missing-chart-category:` | No single category field stated |
| `missing-chart-value:` | No numeric value field stated |

The confidence layer only checks parameter sufficiency for `CREATE_CHART` and
does not add fields to Step 3/4 schemas.

---

## 3. Planning and validation

`planning/planner.py` emits exactly `ScanNode(scan1) -> ChartNode(chart1)`:

* resolves fields with the existing `FieldResolver` (no new resolution path);
* requires one worksheet, one category field and distinct numeric value fields;
* rejects category-as-value, filters, sorts, aggregates, lookups and joins;
* rejects unsupported chart types with `unsupported-chart-type:`.

`planning/validation.py` admits `ChartNode` only when
`config.phase.current_phase >= 3`; `PivotNode` remains blocked in every phase.
Validation enforces:

* exactly one `ChartNode`, terminal and sourced from the plan's leading scan;
* no nodes other than the scan and the chart;
* supported in historical Phase 3A scope: `{BAR, COLUMN, LINE}`;
* one category field, at least one value field, no duplicates, category not
  reused as a value;
* all fields usable and belonging to the scanned sheet;
* value fields typed `ColumnType.NUMERIC`.

The validator remains the sole `ValidatedPlan` issuer; plan IDs and content
hashes are still derived from canonical AST content only.

---

## 4. Deterministic evaluation

`schemas/execution.py` adds:

* `ChartSeries(name, values)` — JSON-safe numeric series; blanks are `None`.
* `ChartData` — node id, type, optional title, source sheet, category header,
  categories, value headers, series and computed `row_count`.
* `ChartArtifact` — workbook placement metadata returned to the caller.

`execution/evaluator.py` reads the cached scan frame in original row order and
never evaluates formulas or invents zeros:

* category cells become JSON-safe labels (`None` for blanks, ISO strings for
  dates, native numbers/booleans where applicable);
* numeric values are finite floats or `None`; blanks and `NaN` become `None`;
* Excel errors, booleans in value fields, non-numeric and non-finite values
  raise typed `ExecutionError`s;
* axis titles come from the resolved headers (`category_header`, joined value
  headers); `row_count` equals the category count.

---

## 5. Writer-only materialisation

`WriteConfig` gains `chart_sheet_name` (default `Assistant Charts`) and
`chart_anchor_cell` (default `E2`), both validated and overridable through
`EXCEL_ASSISTANT_CHART_SHEET` / `EXCEL_ASSISTANT_CHART_ANCHOR`.

`execution/writer.py` remains the only module that mutates workbooks. In the
historical 3A slice it created or deterministically replaced the helper
worksheet, wrote headers plus cached values, and added exactly one `BarChart`
(`col` or `bar`) or `LineChart` at the configured anchor. If the helper sheet
already existed it was replaced with the stable warning `chart-sheet-replaced`.

Before any mutation, the writer rejects unsafe helper-sheet configurations:
`chart_sheet_name` must differ case-insensitively from the results and table
sheet names (also checked by `WriteConfig` at load time), and it must not
collide with an existing source worksheet unless that sheet is a previously
generated chart helper with the exact expected header row. A collision raises
`ConfigurationError` without deleting or replacing any sheet. Source bytes are
never modified under `copy_only`; in-place policies keep their backup and atomic
replacement behavior.

---

## 6. Execution and response

`execution/executor.py` detects a `ChartNode` in the validated plan and skips
formula generation, linting and recalculation validation entirely. It passes
`ChartData` to the writer, builds `ChartArtifact` metadata, and reports a
chart-specific success message. `pipeline.py` serializes the result unchanged,
so `data["execution"]["chart"]` matches the written workbook.

Phase gating still fires at the orchestration layer with status `unsupported`
and a `requires phase 3` message; no workbook is opened and no output is
written at phases 1–2.

---

## 7. Acceptance evidence

The following criteria record the historical Phase 3A acceptance scope:

| # | Criterion | Status | Evidence |
|---|---|---|---|
| 3A1 | BAR/COLUMN/LINE admitted only at phase ≥ 3 | **Pass** | `test_validation_accepts_chart_plan_at_phase_three`, `test_chart_query_remains_phase_gated_at_phase_two` |
| 3A2 | Unsupported chart types rejected | **Pass** | `test_validation_rejects_unsupported_chart_type_at_phase_three`, planner warning tests |
| 3A3 | One category, numeric values, single sheet | **Pass** | validator tests, planner shape tests |
| 3A4 | Cached values evaluated deterministically | **Pass** | `test_chart_evaluation_uses_cached_values_in_scan_order` |
| 3A5 | Blanks/errors never coerced to zero | **Pass** | `test_chart_helpers_never_invent_values` |
| 3A6 | Writer-only helper sheet + chart | **Pass** | `test_writer_creates_deterministic_helper_sheet_and_chart` |
| 3A7 | Source workbook preserved | **Pass** | executor and pipeline hash assertions |
| 3A8 | Chart metadata in `ExecutionResult` | **Pass** | `test_executor_writes_chart_and_reports_metadata`, pipeline integration tests |
| 3A9 | Phase 1/2 regression | **Pass** | full unit/integration/architecture suites, real Excel COM regression |
| 3A10 | Protected hashes and plan derivation | **Pass** | `pyproject.toml` and `STEP8_1_HARDENING.md` hashes unchanged |
| 3A11 | Unsafe helper-sheet names fail without replacing sheets | **Pass** | config and writer collision regression tests |

---

## 8. Known limitations

* Static charts only: chart data is frozen at execution time from cached cell
  values; it does not update when the source workbook changes.
* One helper worksheet per output workbook, deterministically replaced when it
  is a prior chart helper. A chart plan never writes to the original data sheet;
  the chart helper name must differ from the results and table sheet names, and
  a chart helper name colliding with a source worksheet is rejected.
* One category field and one or more numeric series; no secondary axes,
  combo charts or advanced formatting.
* Native PivotTables, slicers, timelines and Phase 4 pivots remain deferred.
* Excel error values in category or value fields reject the execution with a
  typed error rather than being silently dropped.

---

## 9. Commit boundary

The Phase 1/2 baseline is `2cefc5f0cdfed4ad4616f15c1210f634039a0000` and is
already pushed to `origin/master`. In the original 3A checkpoint, Phase 3A was
intentionally uncommitted and untracked by the remote until independent audit
and explicit approval, to be recorded as a separate commit; the baseline
remains independently identifiable on GitHub. Current Phase 3B commit-readiness
status is recorded in `docs/ARCHITECTURE.md`.
