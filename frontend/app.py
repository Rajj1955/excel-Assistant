r"""Step 9 Streamlit frontend entry point.

Run from the repository root with::

    .\.venv\Scripts\python.exe -m streamlit run .\frontend\app.py

The app is a thin consumer of :func:`excel_assistant.pipeline.run_query`. It
never imports the NLU, planning, validation or execution internals, never
interprets the query itself, and never writes a workbook directly.
"""

from __future__ import annotations

import sys
from pathlib import Path
from uuid import uuid4

_REPO_ROOT = Path(__file__).resolve().parents[1]
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

import streamlit as st

from excel_assistant.config import load_config
from excel_assistant.schemas.api import AssistantResponse, ResponseStatus
from excel_assistant.schemas.workbook import HeaderMode
from frontend.service import (
    FrontendError,
    build_header_config,
    execution_data,
    formula_display,
    new_workspace,
    output_attachment,
    prepare_workbook,
    response_json,
    run_assistant,
    schema_columns,
    status_label,
    table_records,
    value_display,
    write_policy_options,
)

_QUERY_PLACEHOLDER = (
    "e.g. sum salary where region is West, or "
    "sort employees by salary descending"
)


def _ensure_state() -> None:
    if "workspace" not in st.session_state:
        st.session_state["workspace"] = str(new_workspace())
    if "session_id" not in st.session_state:
        st.session_state["session_id"] = f"streamlit-{uuid4().hex[:12]}"
    if "response" not in st.session_state:
        st.session_state["response"] = None
    if "last_query" not in st.session_state:
        st.session_state["last_query"] = ""


def _clear_result() -> None:
    st.session_state["response"] = None
    st.session_state["last_query"] = ""


def _render_warnings(response: AssistantResponse) -> None:
    if not response.warnings:
        return
    with st.expander(f"Warnings ({len(response.warnings)})"):
        for warning in response.warnings:
            st.warning(warning)


def _render_clarification(response: AssistantResponse) -> None:
    st.caption(
        "The one-shot library facade cannot resume a clarification action. "
        "Rephrase the request in the query box and run it again."
    )
    if response.quick_replies:
        st.markdown("**Backend suggestions**")
        for reply in response.quick_replies:
            st.markdown(f"- {reply.label}")
    if response.allow_free_text:
        st.caption("Free-text corrections are supported.")


def _render_unsupported(response: AssistantResponse) -> None:
    unsupported = response.unsupported
    if unsupported is None:
        return
    st.markdown(
        f"**Operation:** `{unsupported.operation}`  \n"
        f"**Required phase:** {unsupported.required_phase}"
    )


def _render_error(response: AssistantResponse) -> None:
    error = response.error
    if error is None:
        return
    st.caption(f"Error code: `{error.code}`")
    if error.details:
        with st.expander("Error details"):
            st.json(error.details)


def _render_success(response: AssistantResponse) -> None:
    execution = execution_data(response)
    value = value_display(response)
    if value is not None:
        st.metric("Independent result", value)
        value_payload = execution.get("value") if execution else None
        if isinstance(value_payload, dict) and value_payload.get("engine"):
            st.caption(
                f"Computed by `{value_payload['engine']}`. "
                "Excel does not recalculate the workbook during this run."
            )

    formula = formula_display(response)
    if formula:
        st.markdown("**Generated formula**")
        st.code(formula, language="text")
        if execution is not None and execution.get("formula_written") is not None:
            written = bool(execution["formula_written"])
            st.caption(
                "Formula written to the output workbook."
                if written
                else "Formula not written to the output workbook."
            )

    records = table_records(response)
    if records:
        st.markdown("**Table result**")
        st.dataframe(records, hide_index=True)
        st.caption(f"{len(records)} row(s)")
    elif execution is not None and execution.get("table"):
        st.info("The table result is empty: no rows matched the query.")

    columns = schema_columns(response)
    if columns:
        st.markdown("**Workbook columns**")
        st.dataframe(columns, hide_index=True)

    attachment = output_attachment(response)
    if attachment is not None:
        st.download_button(
            "Download output workbook",
            data=attachment.data,
            file_name=attachment.filename,
            mime=attachment.mime_type,
            key="download_output",
        )

    if execution is None and not columns and response.data:
        st.json(response.data)


def _render_details(response: AssistantResponse) -> None:
    data = response.data
    plan_keys = (
        "intent",
        "plan_status",
        "plan_rejection",
        "plan_id",
        "plan_hash",
        "workbook_hash",
        "plan_reasons",
    )
    plan = {key: data[key] for key in plan_keys if key in data}

    with st.expander("Plan and provenance"):
        if plan:
            st.json(plan)
        else:
            st.caption("No plan metadata is present for this response.")

        for label, key in (
            ("Validation", "validation"),
            ("Fidelity preflight", "fidelity"),
            ("Source integrity", "source_integrity"),
        ):
            payload = data.get(key)
            if payload:
                st.markdown(f"**{label}**")
                st.json(payload)

        execution = execution_data(response)
        audit = execution.get("audit") if execution else None
        if audit:
            st.markdown("**Audit**")
            st.json(audit)

    with st.expander("Raw response"):
        st.code(response_json(response), language="json")


def _render_response(response: AssistantResponse) -> None:
    st.divider()
    last_query = st.session_state.get("last_query", "")
    if last_query:
        st.caption(f"Query: {last_query}")

    label = status_label(response)
    if response.status is ResponseStatus.OK:
        st.success(f"{label}: {response.message}")
    elif response.status is ResponseStatus.CLARIFICATION_REQUIRED:
        st.info(f"{label}: {response.message}")
    elif response.status is ResponseStatus.UNSUPPORTED:
        st.warning(f"{label}: {response.message}")
    else:
        st.error(f"{label}: {response.message}")

    _render_warnings(response)

    if response.status is ResponseStatus.CLARIFICATION_REQUIRED:
        _render_clarification(response)
    elif response.status is ResponseStatus.UNSUPPORTED:
        _render_unsupported(response)
    elif response.status is ResponseStatus.ERROR:
        _render_error(response)
    else:
        _render_success(response)

    _render_details(response)


def main() -> None:
    st.set_page_config(
        page_title="Excel Assistant",
        page_icon="📊",
        layout="wide",
    )
    _ensure_state()
    config = load_config()

    st.title("Excel Assistant")
    st.caption(
        "Offline natural-language analysis and safe workbook writing. "
        "Values come from the backend's independent computation, not from Excel."
    )

    options = write_policy_options()
    option_labels = [option.label for option in options]
    option_values = [option.value for option in options]

    with st.sidebar:
        st.header("Workbook")
        uploaded = st.file_uploader(
            "Upload an .xlsx or .xlsm workbook",
            type=["xlsx", "xlsm"],
            key="workbook_upload",
            on_change=_clear_result,
            help=(
                "The file is processed in a temporary workspace. Your local "
                "file is never modified."
            ),
        )

        policy_label = st.selectbox(
            "Write policy",
            option_labels,
            index=0,
            key="write_policy",
            help=(
                "Both policies write only inside the temporary workspace. "
                "The generated workbook is offered as a download."
            ),
        )
        policy = option_values[option_labels.index(policy_label)]

        with st.expander("Advanced workbook options"):
            header_start = st.number_input(
                "Header starts at row",
                min_value=1,
                max_value=1_048_576,
                value=1,
                step=1,
                key="header_start",
            )
            header_rows = st.number_input(
                "Header row count",
                min_value=1,
                max_value=20,
                value=1,
                step=1,
                key="header_rows",
            )
            if header_rows == 1:
                header_mode = HeaderMode.SINGLE
                st.caption("Single header row.")
            else:
                mode_label = st.selectbox(
                    "Multi-row header mode",
                    (
                        "Flatten parent and child headers",
                        "Keep hierarchical header paths",
                    ),
                    key="header_mode",
                )
                header_mode = (
                    HeaderMode.MULTI_ROW_FLAT
                    if mode_label.startswith("Flatten")
                    else HeaderMode.MULTI_ROW_HIERARCHICAL
                )
            fill_forward = st.checkbox(
                "Fill merged header cells forward",
                value=True,
                key="fill_forward",
            )

        st.divider()
        st.caption(f"Session: `{st.session_state['session_id']}`")
        st.caption(
            "The assistant pipeline runs offline; this app adds no outbound "
            "network calls."
        )
        st.button(
            "Clear result",
            key="clear_result",
            on_click=_clear_result,
        )

    query = st.text_area(
        "Ask a question about the workbook",
        key="query_text",
        height=110,
        max_chars=config.query.max_chars,
        placeholder=_QUERY_PLACEHOLDER,
        help=(
            "The backend interprets the query exactly once. The UI never "
            "plans, validates or executes it directly."
        ),
    )
    run_clicked = st.button(
        "Run query",
        type="primary",
        key="run_query",
    )

    if run_clicked:
        if uploaded is None:
            st.error("Upload an .xlsx or .xlsm workbook first.")
        elif not query.strip():
            st.error("Enter a query first.")
        else:
            try:
                header_config = build_header_config(
                    start_row=int(header_start),
                    row_count=int(header_rows),
                    mode=header_mode,
                    fill_forward_merged=bool(fill_forward),
                )
                workbook_path = prepare_workbook(
                    uploaded.getvalue(),
                    uploaded.name,
                    st.session_state["workspace"],
                )
                with st.spinner("Running the offline pipeline..."):
                    response = run_assistant(
                        query,
                        workbook_path,
                        write_policy=policy,
                        header_config=header_config,
                        session_id=st.session_state["session_id"],
                        config=config,
                    )
                st.session_state["response"] = response
                st.session_state["last_query"] = query.strip()
            except FrontendError as exc:
                st.session_state["response"] = None
                st.error(str(exc))
            except ValueError as exc:
                st.session_state["response"] = None
                st.error(f"Invalid workbook options: {exc}")
            except OSError as exc:
                st.session_state["response"] = None
                st.error(f"Could not prepare the workbook: {exc}")
            except Exception as exc:  # pragma: no cover - defensive UI guard
                st.session_state["response"] = None
                st.error("The query failed unexpectedly.")
                st.exception(exc)

    response = st.session_state.get("response")
    if isinstance(response, AssistantResponse):
        _render_response(response)
    else:
        st.info(
            "Upload a workbook, enter a query, and run it. The backend "
            "returns a value, a table, schema metadata, or a typed rejection."
        )


if __name__ == "__main__":
    main()
