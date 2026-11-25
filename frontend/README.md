# Excel Assistant — Streamlit frontend

This is the Step 9 UI. It is a thin consumer of
`excel_assistant.pipeline.run_query()`:

- uploads an `.xlsx` or `.xlsm` workbook into a temporary workspace;
- sends one natural-language query through the existing Step 8 facade;
- displays values, tables, schema metadata, clarifications, unsupported
  operations and typed errors from the shared `AssistantResponse`;
- offers the generated workbook for download.

It does **not** import the NLU, planning, validation or execution internals,
does not interpret or replan the query, and does not write a workbook itself.
Your local original is never modified: the frontend always operates on uploaded
bytes in a temporary directory.

## Run

From the repository root:

```powershell
.\.venv\Scripts\python.exe -m pip install -e ".\backend[ui]" --no-build-isolation
.\.venv\Scripts\python.exe -m streamlit run .\frontend\app.py
```

The UI exposes `copy_only` and `in_place_with_backup`. Unconditional in-place
overwrite remains available only through the CLI/API.

## Controls

- **Workbook** — `.xlsx` / `.xlsm` upload, processed in a temporary workspace.
- **Write policy** — create a new output workbook, or update the temporary copy
  with a backup.
- **Advanced workbook options** — header start row, header row count, multi-row
  header mode, and merged-header fill-forward.
- **Query** — one natural-language request at a time.
- **Run query** — invokes the real pipeline exactly once per submission.
- **Download output workbook** — appears when execution produced a workbook.

## Test

The backend test suite covers the pure helpers, the real pipeline through the
helper layer, the Streamlit app via `streamlit.testing.v1.AppTest`, and the
structural frontend boundary. See `docs/STEP9_STREAMLIT_FRONTEND.md`.
