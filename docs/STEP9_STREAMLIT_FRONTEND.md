# Step 9 — Streamlit Frontend

**Scope:** the Streamlit UI, its pure helper layer, boundary guards, tests and
this record. No backend production module was changed as part of Step 9 itself.
The later D-059 query-binding remediation did change backend Step 3/6 modules
and is recorded separately in `docs/DECISIONS.md`. Steps 0–8 contracts remain
frozen; `docs/STEP8_1_HARDENING.md` is untouched.

**Baseline:** Step 6.1 completion at `3137fe5`, with 792 passing tests.

---

## 1. Boundary

Step 9 is a consumer of the existing library API, not a second pipeline.

```text
Streamlit widgets (app.py)
        |
        v
frontend.service (pure helpers, no Streamlit import)
        |
        v
excel_assistant.pipeline.run_query()   <- the only interpretation/execution path
        |
        v
AssistantResponse
        |
        v
Streamlit rendering
```

`frontend/app.py` owns widget state, upload handling and rendering.
`frontend/service.py` owns the only call to `run_query()`. It does not import
Streamlit, and neither module imports the NLU, planning, validation, execution
or workbook internals. The app's only backend imports are the config loader, the
shared response and workbook schemas, and the helper module. The frontend never
reads or writes an `.xlsx` file with `openpyxl`/`pandas`; it only moves uploaded
bytes into a temporary file and reads the generated output file back for
download.

Architecture tests enforce this contract:

- `backend/tests/architecture/test_step9_frontend_boundaries.py` checks the
  frontend file set, forbidden stage imports, forbidden workbook libraries, the
  single `run_query` reference in `service.py`, the streamlit-free helper
  layer, the app's allowed backend imports and the absence of backend imports
  of `frontend`.

## 2. Files

| Path | Purpose |
|---|---|
| `frontend/app.py` | Streamlit entry point and rendering |
| `frontend/service.py` | Pure helpers; single `run_query()` call |
| `frontend/__init__.py` | Package marker |
| `frontend/README.md` | Run and test instructions |
| `backend/tests/unit/test_frontend_service.py` | Helper unit tests |
| `backend/tests/integration/test_frontend_flow.py` | Real pipeline through the helper layer |
| `backend/tests/integration/test_streamlit_app.py` | `streamlit.testing.v1.AppTest` UI tests |
| `backend/tests/architecture/test_step9_frontend_boundaries.py` | Structural guards |
| `backend/tests/integration/test_step9_live_browser.py` | Opt-in real Streamlit/Playwright smoke |

## 3. Upload and workspace handling

- The uploader accepts `.xlsx` and `.xlsm`.
- `safe_filename()` reduces the upload to a basename, replaces unsafe
  characters, and rejects unsupported suffixes.
- `prepare_workbook()` rejects empty and oversized uploads (50 MiB limit) and
  writes the bytes into a per-session temporary workspace created with
  `tempfile.mkdtemp()`.
- The user's original local file is never opened or modified. Both offered
  write policies operate on the temporary copy, and the generated workbook is
  offered through `st.download_button`.
- The generated workbook is read from `execution.output_path` only after the
  pipeline returns it. A missing or unreadable file simply omits the download
  button.

## 4. Query execution

`run_assistant()` is the only execution entry point:

```python
response = run_assistant(
    query,
    workbook_path,
    write_policy=policy,
    header_config=header_config,
    session_id=st.session_state["session_id"],
    config=load_config(),
)
```

It trims the query, validates that a query and workbook exist, then calls
`excel_assistant.pipeline.run_query()` exactly once. `runner` is an optional
test seam; production uses the real function. There is no retry, replanning,
intent detection, column resolution or evaluation in the frontend.

The UI offers:

- **Write policy:** `copy_only` (default) and `in_place_with_backup`.
  Unconditional `in_place` is deliberately not offered; it remains available
  through the CLI/API.
- **Header options:** header start row, header row count, flat or hierarchical
  multi-row mode, and merged-header fill-forward. `build_header_config()`
  normalizes these into the backend `HeaderConfig`, forcing `single` for one
  row and `multi_row_flat` when a multi-row count is combined with `single`.

One submission creates one `AssistantResponse`; the response is kept in
session state so subsequent widget reruns do not re-run the query.

## 5. Response rendering

| Response | Rendering |
|---|---|
| `OK` with `execution.value` | Metric with the independently computed value, engine caption |
| `OK` with `execution.formula` | Formula code block and `formula_written` caption |
| `OK` with `execution.table` | `st.dataframe` with column-keyed records; empty-table notice |
| `OK` schema query | Workbook column metadata table |
| `OK` with `execution.output_path` | Download button for the generated workbook |
| `CLARIFICATION_REQUIRED` | Message, informational quick-reply labels, free-text guidance; no dialogue action is submitted |
| `UNSUPPORTED` | Warning with operation and required phase |
| `ERROR` | Error message, error code and expandable details |
| Any response | Warnings expander, plan/provenance expanders, raw JSON expander |

Values are rendered from the backend's independent computation. The UI states
that Excel does not recalculate formulas during a run. Missing values are shown
as `—`, `NaN` as `NaN`, and backend error text as provided.

## 6. Tests

The new tests are:

- **28 helper unit tests** for filename and size validation, header
  normalization, single-call forwarding, value/table/formula/schema/attachment
  projections, strict JSON serialization, status labels and the policy set.
- **5 real-pipeline integration tests** covering an aggregate, a sorted table,
  the Step 6.1 planning rejection, schema metadata and the backup-policy
  temp-copy guarantee, all through `run_assistant()`.
- **6 architecture guards** described in §1.
- **12 Streamlit `AppTest` tests** covering initial controls, an aggregate run,
  a sorted table, schema columns, a planning rejection, clarification guidance,
  an unsupported operation, invalid/empty/oversized uploads, a macro-enabled
  upload and clearing a previous result when the upload changes.
- **3 opt-in live Streamlit/Playwright tests** for the exact four business
  queries, visible values/rows, downloaded workbook contents, console/page
  errors, source hash, a cleared upload and download cancellation. Set
  `EXCEL_ASSISTANT_LIVE_BROWSER=1` and
  `EXCEL_ASSISTANT_SMOKE_WORKBOOK=<path>` to run them.

Full documented suite:

```powershell
cd backend
$env:PYTHONIOENCODING='utf-8'; ..\.venv\Scripts\python.exe -B -m pytest -q -p no:cacheprovider -o addopts=""
```

Result: **876 passed, 3 skipped** (792 baseline + 46 Step 9 tests + 26 D-059
query-binding regressions + 12 later frontend/upload regressions). The
`AppTest` cases skip when the optional `ui` extra is not installed; the live
browser cases skip unless both opt-in environment variables are set. The count
above is for the development environment with Streamlit installed.

## 7. Limitations and non-goals

- **No dialogue resume loop.** A clarification displays the message and the
  backend's suggested reply labels, but the buttons are not actionable. The
  one-shot facade exposes no clarification action or resume argument: quick
  reply values are control tokens such as `confirm`, `cancel` and `rephrase`, so
  loading one into the query box would silently create a new query rather than
  resume the pending decision. The user rephrases in free text.
- **No history, comparison or batch mode.** One workbook and one query per
  submission.
- **Temporary files are not automatically deleted.** The workspace is isolated
  per session, but Streamlit offers no reliable session-shutdown hook. The
  operating system's temporary-directory policy owns cleanup.
- **No direct original-file writes.** Because uploads are copied into the
  workspace, `in_place_with_backup` updates the temporary copy and its backup
  there; the local original is always untouched.
- **No Excel recalculation.** The UI displays backend-computed values and the
  generated formula, exactly as the API reports them.
- **No custom HTTP API.** Streamlit serves the UI over its own local HTTP
  server, but the app adds no endpoint, HTTP client or outbound call. The
  assistant pipeline itself runs offline.
- **Streamlit is optional.** It lives in the existing `ui` extra; the backend
  package does not import it.

## 8. Verification summary

- Step 9's own production code is confined to `frontend/`; the later D-059
  remediation changed backend Step 3/6 modules and is documented separately.
- Tests are additive under `backend/tests/`.
- `docs/STEP8_1_HARDENING.md` is byte-identical to `HEAD`.
- The Step 6.1 LOW findings and the Step 3 trailing-sort NLU limitation remain
  recorded in `docs/STEP6_1_PLAN_SHAPE_HARDENING.md` and are unaffected.

## 9. Independent audit and remediation

An independent read-only audit of the Step 9 boundary, rendering, tests and
documentation returned **PASS WITH NON-BLOCKING FINDINGS**. It confirmed the
single `run_query()` path, upload safety, response-shape coverage, the real
pipeline tests and the absence of backend production changes in Step 9 itself.

The MEDIUM finding was that clarification quick-reply values are dialogue
control tokens (`confirm`, `cancel`, `rephrase`, intent ids), not query text.
The UI no longer turns them into clickable actions or loads them into the query
box; it displays the labels as informational suggestions and requires a
rephrased free-text query. This preserves the one-shot facade boundary without
adding a dialogue engine.

The LOW findings were also addressed where useful: unreadable output files now
omit the download button instead of raising during rendering; the offline/HTTP
wording is precise; the architecture guards now cover aliased stage imports from
the package root, dynamic imports, direct pipeline module imports in the app and
additional workbook reader libraries; `AppTest` now covers table and schema
rendering; assertions derive expected messages from the response; status-label
coverage is asserted against the enum; and non-finite display values are handled
explicitly.

Acknowledged residual LOW items: `build_header_config()` deliberately normalizes
UI choices before the backend `HeaderConfig` remains the authoritative validator;
temporary workspaces rely on OS cleanup (§7); and helper unit tests use small
synthetic payloads while the integration tests verify real response shapes.

**Final state:** no blocking audit findings; 876 tests pass and 3 opt-in
live-browser tests are skipped under the documented command.
