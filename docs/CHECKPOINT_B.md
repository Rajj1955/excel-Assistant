# Checkpoint B — Workbook Intelligence

**Scope.** Step 2: safe workbook opening, format validation, content identity,
header resolution (single-row, multi-row, merged), worksheet schema extraction,
type inference, diagnostics, reliability, and the `schema` CLI command.

**Status.** Complete and approved (Checkpoint B). No NLU, planning, formula
generation, execution/writing or UI logic is included in this checkpoint.

---

## 1. Implementation map

| File | Responsibility |
|---|---|
| `excel_assistant/normalization.py` | Shared `cell_text`, `normalize_header`, header-path formatting and canonical header keys |
| `workbook/normalization.py` | Stable re-export path for workbook consumers |
| `workbook/source.py` | Path/extension/container validation, SHA-256 streaming hash, formula and cached-value workbook views |
| `workbook/headers.py` | Header-grid reading, merged-range fill-forward, path assembly, header diagnostics |
| `workbook/extraction.py` | Data scan, type inference, samples, warning generation, `SheetMeta` / `WorkbookSchema` assembly |
| `workbook/__init__.py` | Public workbook API |
| `cli.py` | `schema` command with JSON output and typed error payloads |
| `tests/integration/test_workbook_schema.py` | Real-workbook scenarios and failure paths |
| `tests/performance/test_workbook_performance.py` | 5,000-row extraction budget |
| `tests/unit/test_workbook_normalization.py` | Shared normalization and canonical key tests |

Public entry points:

```python
from excel_assistant.schemas.workbook import HeaderConfig, HeaderMode
from excel_assistant.workbook import (
    extract_sheet_schema,
    extract_workbook_schema,
    load_workbook_schema,
    open_workbook_source,
)
```

`load_workbook_schema(path, header_config=..., sheet_header_configs=...,
sample_limit=5)` is the single-call path. It opens both workbook views, extracts
the schema and closes both handles even on failure.

---

## 2. Safe loading and identity

* Accepted formats: `.xlsx` and `.xlsm`. `.xls`, `.xlsb`, extensionless files
  and every other extension are rejected with
  `UnsupportedWorkbookFormatError`.
* Password-protected/encrypted OOXML files are detected by the OLE2 container
  signature and rejected with `PasswordProtectedWorkbookError` before openpyxl
  sees them.
* Empty, non-ZIP, truncated or structurally incomplete packages raise
  `CorruptWorkbookError`. Missing `[Content_Types].xml` or `xl/workbook.xml`
  is reported explicitly.
* Access-denied reads raise `WorkbookLockedError`; unreadable paths raise
  `WorkbookNotFoundError` or `WorkbookError`.
* Chart sheets that openpyxl cannot parse because of a missing drawing
  relationship are reported as `WorkbookStructureError`, not an unhandled
  library `AttributeError`.
* The file is hashed with streamed SHA-256. `workbook_id = "wb_" + first 32 hex
  characters`; `workbook_hash` stores the full digest. Renaming identical bytes
  preserves the identity; changing content changes it.
* The loader opens two read-only views: formulas (`data_only=False`) and cached
  values (`data_only=True`). Neither view is saved. Schema extraction does not
  load the VBA blob; writing later will independently open with
  `keep_vba=True` as required by the write policy.

---

## 3. Header resolution

`HeaderConfig(start_row, row_count, mode, fill_forward_merged)`:

* `start_row` is **1-based**; `row_count` is 1..20; the whole range must fit
  inside Excel's 1,048,576-row grid.
* `single` requires one row; multi-row modes require more than one.
* `start_row` may be overridden per worksheet through `sheet_header_configs`;
  unknown sheet names and case-colliding duplicate keys raise
  `WorkbookStructureError`.

Resolution behaviour:

* Excel stores a merged value only in its top-left anchor. With
  `fill_forward_merged=True` (default), the anchor value is propagated to every
  header cell in the range intersection.
* `ColumnMeta.is_merged` records participation in a merged header range;
  `fill_forward_applied` records whether a value was propagated into that
  column. The two flags are independent.
* `multi_row_flat` joins levels with a space (`"Total Salary"`).
* `multi_row_hierarchical` preserves levels (`("Sales", "Q1")`). A repeated
  level is collapsed only when the duplicate cell came from merged-cell
  fill-forward; genuinely repeated header rows are preserved.
* Empty header cells stay empty. The column remains addressable by letter and
  is flagged `is_empty_header=True`; no header is invented.
* A merge that begins above the configured header rows is read from its anchor
  when fill-forward is enabled. If fill-forward is disabled, the header cell
  remains empty and a warning explains that the anchor is outside the header.
* A merge that starts in the header and continues into the data region is
  reported as informational; fill-forward still applies only inside the header
  intersection.

---

## 4. Data extraction and types

* `row_count` = data rows from the row after the header range through the last
  non-empty row in the used rectangle, including interior blank rows.
* `column_count` = addressable columns. Header-only columns and data-only
  columns are included; blank separator columns are skipped.
* Column identity is structural: `"<sheet>!<letter>"`, e.g. `Employees!C`.
  `WorkbookSchema.identity()` adds the workbook hash-derived id. Header text is
  never identity.
* Type inference is conservative:
  * all values numeric → `numeric`
  * all values text → `text`
  * all values date/time → `date`
  * all values boolean → `boolean`
  * header but no values → `empty`
  * mixed concrete types → `unknown` plus a warning
  * uncached formulas → `unknown`
  * Excel error values (`#DIV/0!`, `#N/A`, ...) → `unknown`, never text/zero
* Cached formula values are used for type and samples. A formula with no cached
  value is counted as structural content but its value is unknown; it is never
  coerced to `0`.
* Samples default to five values per column, including the original `bool`,
  finite `int`/`float` and ISO date/time strings. Long strings are truncated for
  diagnostics only.
* All worksheets are included, including `hidden` and `veryHidden` sheets, with
  an informational warning. Chart sheets are not worksheets; loadable chart
  sheets are skipped with an informational workbook warning.

---

## 5. Diagnostics and reliability

`WorkbookSchema.is_reliable` is false only when at least one ERROR-severity
warning exists, either at workbook level or on any worksheet. A workbook cannot
be reliable while a worksheet is unreliable; the contract enforces this.

| Code | Severity | Meaning |
|---|---|---|
| `no-worksheets` | ERROR | Workbook has no worksheets |
| `no-header-detected` | ERROR | Data exists but no configured header cell contains text |
| `header-range-outside-sheet` | ERROR | Configured header rows extend past the used range |
| `empty-header` | WARNING | Data column has no header text; letter-addressable |
| `duplicate-header` | WARNING | Normalized header/key appears on multiple columns |
| `mixed-data-types` | WARNING | No single concrete column type can be inferred |
| `unknown-data-type` | WARNING | Values could not be classified |
| `excel-error-values` | WARNING | Cells contain Excel error values |
| `uncached-formula-values` | WARNING | Data formulas have no cached value |
| `uncached-header-formula` | WARNING | Header formulas have no cached value |
| `merged-header-fill-disabled` | WARNING | A merged header needs fill-forward, which is disabled (spanned cells or anchor outside the header) |
| `no-tabular-data` | WARNING | No header/data cells in the configured region |
| `empty-sheet` | INFO | Sheet has no values; reliable with zero columns |
| `hidden-sheet` | INFO | Sheet is hidden/very hidden but included |
| `data-above-header` | INFO | Rows before the configured header contain values |
| `blank-columns-skipped` | INFO | Blank separator columns inside the used range |
| `blank-data-rows` | INFO | Interior blank rows inside the data range |
| `empty-column` | INFO | Header exists but the column has no data values |
| `merged-header-extends-into-data` | INFO | Merge starts in the header and crosses into data |
| `chart-sheet-skipped` | INFO | Workbook-level: chart sheet is not a worksheet |

Deliberate consequences:

* Duplicate, empty, merged, mixed-type and blank-row/column structures do **not**
  make the schema globally unreliable. They are reported so resolution can ask
  for clarification later. Only genuine structural failures do.
* `columns_by_header_key()` returns **all** candidates, never the first match.
  The same header in two worksheets keeps two distinct column keys.
* The canonical header key is derived from normalized path levels, joined by
  `|` (for example `sales|q1`). The original and normalized display forms remain
  separate fields.
* Warning order is deterministic for reproducible evidence.

---

## 6. Evidence: real-workbook scenarios

| Scenario | Test |
|---|---|
| Single-row header, dtypes, samples, identity | `test_single_header_schema_and_types` |
| Multi-row hierarchical + merged headers | `test_multi_row_hierarchical_merged_header` |
| Repeated non-merged header levels preserved | `test_repeated_non_merged_header_levels_are_preserved` |
| Multi-row flat header | `test_multi_row_flat_header_joins_lines_with_space` |
| Empty and duplicate headers | `test_empty_header_and_duplicate_headers_are_preserved` |
| Blank data rows and blank separator columns | `test_blank_rows_and_blank_columns_are_reported` |
| Mixed dtypes | `test_mixed_data_types_are_unknown_and_warned` |
| Excel error values | `test_excel_error_values_are_unknown_not_text_or_zero` |
| Preamble before configured header | `test_preamble_before_configured_header_row` |
| Header range outside sheet | `test_header_range_outside_sheet_is_unreliable` |
| Empty worksheet | `test_empty_sheet_is_reliable_with_an_informational_warning` |
| Uncached data formulas | `test_uncached_formula_values_are_not_coerced_to_zero` |
| Cached formula headers and values | `test_cached_formula_values_are_used_for_headers_and_types` |
| Data without headers | `test_data_without_headers_is_unreliable_but_structurally_preserved` |
| Per-sheet configuration | `test_per_sheet_header_configuration_and_unknown_sheet_error` |
| Fill-forward disabled | `test_disabling_merged_header_fill_forward_is_explicit` |
| Merge anchor above header | `test_merged_anchor_above_header_with_fill_disabled_is_explained` |
| `.xlsm` accepted, `.xls`/`.xlsb` rejected | `test_xlsm_is_accepted_and_xls_is_rejected` |
| Corrupt, protected, incomplete, missing | `test_corrupt_password_protected_and_missing_files` |
| Hidden worksheets | `test_hidden_worksheets_are_included_with_a_warning` |
| Loadable chart sheet skipped | `test_loadable_chart_sheet_is_skipped_with_an_informational_warning` |
| Unreadable chart sheet is typed | `test_unreadable_chart_sheet_is_a_typed_structure_error` |
| Hash stable across rename, changes with content | `test_content_hash_is_stable_across_rename_and_changes_with_content` |
| Extraction leaves the source bytes untouched | `test_schema_extraction_never_modifies_the_source_workbook` |
| Same header in two sheets never collapsed | `test_same_header_in_two_sheets_is_never_collapsed` |
| Sample limit | `test_sample_limit_is_respected` |
| CLI JSON and error payloads | `test_cli_schema_command` |
| Large-sheet budget | `test_schema_extraction_scales_to_five_thousand_rows` |

Additional unit evidence covers cell rendering, Unicode/whitespace
normalization, path assembly, canonical keys, header-range grid bounds and
contract round-trips.

### 6a. Header reconstruction regression evidence

`test_merge_metadata_distinguishes_fill_forward_from_repeated_text` builds two
workbooks and asserts the raw cell structure, the Excel merge metadata and the
reconstructed header path in one test:

| | Case 1 — actual vertical merge | Case 2 — independent identical cells |
|---|---|---|
| Source cells | `A1="Employee"`, `A2` is a `MergedCell` with `None` | `A1="Sales"`, `A2="Sales"` as two ordinary `Cell` objects |
| `merged_cells.ranges` | `["A1:A2"]` | `[]` |
| Raw header values for column A | `("Employee", "Employee")` | `("Sales", "Sales")` |
| Per-row fill-forward evidence | `(False, True)` | `(False, False)` |
| Reconstructed `header_path` | `("Employee",)` | `("Sales", "Sales")` |
| `header_original` | `"Employee"` | `"Sales | Sales"` |
| `header_key` | `"employee"` | `"sales|sales"` |
| `is_merged` / `fill_forward_applied` | `True` / `True` | `False` / `False` |

The collapse therefore depends on Excel's merge range plus the per-cell
fill-forward evidence, not on textual equality. Both cases pass, and the full
suite remains green.

---

## 7. Acceptance criteria

| # | Criterion | Status | Evidence |
|---|---|---|---|
| B1 | Only `.xlsx`/`.xlsm` are accepted; `.xls` is rejected with a typed error | **Pass** | `source.py`, `test_xlsm_is_accepted_and_xls_is_rejected` |
| B2 | Corrupt, encrypted, missing and unreadable files fail with specific typed errors | **Pass** | `test_corrupt_password_protected_and_missing_files`, `test_unreadable_chart_sheet_is_a_typed_structure_error` |
| B3 | Workbook identity is content-derived and stable across renames | **Pass** | `test_content_hash_is_stable_across_rename_and_changes_with_content` |
| B4 | Header configuration is 1-based, validated and per-sheet overridable | **Pass** | `schemas/workbook.py`, `test_per_sheet_header_configuration_and_unknown_sheet_error` |
| B5 | Single-row, multi-row flat and multi-row hierarchical headers work | **Pass** | tests listed in §6 |
| B6 | Merged headers fill forward by default and record audit flags | **Pass** | `test_multi_row_hierarchical_merged_header`, `test_disabling_merged_header_fill_forward_is_explicit` |
| B7 | Empty, duplicate and missing headers are preserved and reported | **Pass** | `test_empty_header_and_duplicate_headers_are_preserved`, `test_data_without_headers_is_unreliable_but_structurally_preserved` |
| B8 | Blank rows/columns and mixed dtypes are reported without data loss | **Pass** | `test_blank_rows_and_blank_columns_are_reported`, `test_mixed_data_types_are_unknown_and_warned` |
| B9 | Multiple worksheets, hidden sheets and duplicate cross-sheet names are handled | **Pass** | `test_hidden_worksheets_are_included_with_a_warning`, `test_same_header_in_two_sheets_is_never_collapsed` |
| B10 | Uncached formulas and Excel errors are unknown, never coerced to text or zero | **Pass** | `test_uncached_formula_values_are_not_coerced_to_zero`, `test_excel_error_values_are_unknown_not_text_or_zero` |
| B11 | Reliability becomes false only for ERROR structural problems | **Pass** | reliability cases in `test_header_range_outside_sheet_is_unreliable`, `test_data_without_headers_is_unreliable_but_structurally_preserved` |
| B12 | CLI `schema` returns JSON or a structured error payload | **Pass** | `test_cli_schema_command` |
| B13 | Extraction reads without writing, hashes, and is covered by a performance budget | **Pass** | `source.py`, `test_schema_extraction_never_modifies_the_source_workbook`, `test_schema_extraction_scales_to_five_thousand_rows` |
| B14 | Full test suite passes | **Pass** | **146 tests passed** (`python -m pytest`) |

---

## 8. Known limitations declared at this checkpoint

These are not silent failures; they are scope boundaries for later phases:

* One table per worksheet (at the configured header rows). Multiple disjoint
  tables on one sheet are not auto-detected.
* Header depth is configured, not inferred from formatting. Advanced
  reconstruction remains possible without a contract change.
* Formulas are never evaluated. Values depend on cached results written by
  Excel; uncached formulas remain unknown.
* Scan cost is proportional to the worksheet used rectangle. Cells carrying only
  formatting can enlarge that rectangle; data is not silently truncated to make
  extraction faster.
* Excel Tables/ListObjects, autofilters, defined names and pivot definitions are
  not yet treated as table metadata. They will be considered when the feature
  that needs them is implemented.
* Chart sheets that openpyxl can load are skipped; ones it cannot parse produce
  a typed `WorkbookStructureError`.
* Schema extraction does not load VBA. `.xlsm` writing in a later step will use
  `keep_vba=True` and keep the extension.

---

## 9. Next step

Step 3: negation-safe NLP preprocessing and the rules-first intent/entity
engine, including the dedicated `not` / `no` / `without` / `excluding` /
`except` / `neither` / `less than` / `greater than` tests required before
planning. Work stops here for Checkpoint B approval.
