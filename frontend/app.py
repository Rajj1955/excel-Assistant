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
from typing import Any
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
    build_clarification_answer,
    build_header_config,
    cancel_clarification,
    commit_status,
    commit_status_label,
    execution_data,
    formula_display,
    new_resume_store,
    new_workspace,
    output_attachment,
    prepare_workbook,
    resume_descriptor,
    run_assistant,
    safe_details,
    safe_error_details,
    safe_response_json,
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

_STUDIO_CSS = """
<style>
  .studio-eyebrow {
    font-size: 0.72rem;
    font-weight: 600;
    letter-spacing: 0.18em;
    text-transform: uppercase;
    opacity: 0.72;
    margin-bottom: 0.1rem;
  }
  .studio-subtitle {
    max-width: 72ch;
    line-height: 1.6;
    opacity: 0.82;
    margin: 0.3rem 0 0.05rem;
  }
  .studio-section {
    font-size: 0.72rem;
    font-weight: 600;
    letter-spacing: 0.14em;
    text-transform: uppercase;
    opacity: 0.72;
    margin: 0.05rem 0 0.6rem;
  }
  .studio-pills {
    margin-top: 0.65rem;
  }
  .studio-pill {
    display: inline-block;
    padding: 0.16rem 0.55rem;
    margin: 0.12rem 0.35rem 0 0;
    border-radius: 999px;
    border: 1px solid rgba(110, 168, 254, 0.32);
    background: rgba(110, 168, 254, 0.10);
    font-size: 0.72rem;
    letter-spacing: 0.03em;
    white-space: nowrap;
  }
  .studio-hint {
    font-size: 0.82rem;
    line-height: 1.5;
    opacity: 0.78;
    margin-top: 0.35rem;
  }
</style>
"""


def _inject_studio_styles() -> None:
    """Inject the small, self-scoped visual foundation for the studio shell."""

    st.markdown(_STUDIO_CSS, unsafe_allow_html=True)


def _section_label(text: str) -> None:
    """Render a consistent, quiet section label above a surface."""

    st.markdown(
        f'<div class="studio-section">{text}</div>',
        unsafe_allow_html=True,
    )


def _rotate_resume_state() -> None:
    """Start a new pending lifecycle; old bearer handles cannot be reused."""

    st.session_state["resume_store"] = new_resume_store()
    st.session_state["resume_binding_id"] = f"upload-{uuid4().hex[:12]}"
    st.session_state["pending_descriptor"] = None
    st.session_state["pending_submission"] = None
    st.session_state["resume_request"] = None
    st.session_state["resume_in_flight"] = False


def _ensure_state() -> None:
    if "workspace" not in st.session_state:
        st.session_state["workspace"] = str(new_workspace())
    if "session_id" not in st.session_state:
        st.session_state["session_id"] = f"streamlit-{uuid4().hex[:12]}"
    if "response" not in st.session_state:
        st.session_state["response"] = None
    if "last_query" not in st.session_state:
        st.session_state["last_query"] = ""
    if "resume_store" not in st.session_state:
        st.session_state["resume_store"] = new_resume_store()
    if "resume_binding_id" not in st.session_state:
        st.session_state["resume_binding_id"] = f"upload-{uuid4().hex[:12]}"
    for key in ("pending_descriptor", "pending_submission", "resume_request"):
        if key not in st.session_state:
            st.session_state[key] = None
    if "resume_in_flight" not in st.session_state:
        st.session_state["resume_in_flight"] = False
    if "new_query_claimed" not in st.session_state:
        st.session_state["new_query_claimed"] = False


def _clear_result() -> None:
    st.session_state["response"] = None
    st.session_state["last_query"] = ""
    _rotate_resume_state()


def _claim_new_query() -> None:
    """A fresh query supersedes any pending answer before it can be replayed."""

    st.session_state["new_query_claimed"] = True
    st.session_state["pending_descriptor"] = None
    st.session_state["pending_submission"] = None
    st.session_state["resume_request"] = None


def _claim_quick_reply(value: str, pending_id: str) -> None:
    """Claim one quick reply before Streamlit reruns the script."""

    if st.session_state.get("new_query_claimed"):
        return
    if st.session_state.get("pending_submission") is not None:
        return
    descriptor = st.session_state.get("pending_descriptor")
    if descriptor is None or descriptor.pending_id != pending_id:
        return
    st.session_state["pending_submission"] = {
        "value": value,
        "pending_id": pending_id,
    }


def _clear_pending_answer() -> None:
    st.session_state["pending_descriptor"] = None
    st.session_state["pending_submission"] = None
    st.session_state["resume_request"] = None


def _render_warnings(response: AssistantResponse) -> None:
    if not response.warnings:
        return
    with st.expander(f"Warnings ({len(response.warnings)})"):
        for warning in response.warnings:
            st.warning(warning)


def _render_clarification(response: AssistantResponse) -> None:
    descriptor = resume_descriptor(response)
    if (
        descriptor is not None
        and not descriptor.allow_free_text
        and response.quick_replies
    ):
        st.markdown("**Choose a backend-provided option**")
        for index, reply in enumerate(response.quick_replies):
            st.button(
                reply.label,
                key=f"quick_reply_{descriptor.pending_id}_{index}",
                on_click=_claim_quick_reply,
                args=(reply.value, descriptor.pending_id),
            )
        st.caption(
            "Only the server's exact quick replies may be submitted. "
            "Free-text resume is not supported."
        )
        return

    st.caption(
        "This clarification has no resumable quick reply. Rephrase the request "
        "in the query box and run it again."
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
            st.json(safe_error_details(error))


def _render_success(response: AssistantResponse) -> None:
    execution = execution_data(response)
    value = value_display(response)
    if value is not None:
        st.metric("Independent result", value, border=True)
        value_payload = execution.get("value") if execution else None
        if isinstance(value_payload, dict) and value_payload.get("engine"):
            st.caption(
                f"Computed by `{value_payload['engine']}`. "
                "Excel does not recalculate the workbook during this run."
            )

    formula = formula_display(response)
    if formula:
        with st.container(border=True):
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
        with st.container(border=True):
            st.markdown("**Table result**")
            st.dataframe(records, hide_index=True)
            st.caption(f"{len(records)} row(s)")
    elif execution is not None and execution.get("table"):
        st.info("The table result is empty: no rows matched the query.")

    columns = schema_columns(response)
    if columns:
        with st.container(border=True):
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
        st.json(safe_details(response.data))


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
        st.code(safe_response_json(response), language="json")


def _render_commit_status(response: AssistantResponse) -> None:
    status = commit_status(response)
    if status is not None:
        st.caption(f"Commit status: {commit_status_label(status)}")


def _render_response(response: AssistantResponse) -> None:
    st.divider()
    _section_label("Results")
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
    _render_commit_status(response)

    if response.status is ResponseStatus.CLARIFICATION_REQUIRED:
        _render_clarification(response)
    elif response.status is ResponseStatus.UNSUPPORTED:
        _render_unsupported(response)
    elif response.status is ResponseStatus.ERROR:
        _render_error(response)
    else:
        _render_success(response)

    _render_details(response)


def _submit_pending_answer(
    config: Any,
    uploaded: Any,
    submission: dict[str, str],
) -> None:
    """Submit one claimed quick reply through the CP5 facade only."""

    descriptor = st.session_state.get("pending_descriptor")
    request = st.session_state.get("resume_request")
    active = st.session_state.get("response")
    active_descriptor = (
        resume_descriptor(active) if isinstance(active, AssistantResponse) else None
    )
    if (
        descriptor is None
        or request is None
        or active_descriptor is None
        or active_descriptor != descriptor
        or descriptor.session_id != st.session_state["session_id"]
        or descriptor.binding_id != st.session_state["resume_binding_id"]
    ):
        st.error("That clarification is no longer active for this session and upload.")
        _clear_pending_answer()
        return
    if uploaded is None:
        st.error("Upload the same workbook again before answering.")
        _clear_pending_answer()
        return

    value = submission.get("value", "")
    allowed = {reply.value for reply in active.quick_replies}
    if value not in allowed:
        st.error("That option was not offered by the backend.")
        _clear_pending_answer()
        return
    if value == "cancel":
        try:
            cancelled = cancel_clarification(
                descriptor,
                st.session_state["resume_store"],
                binding_id=st.session_state["resume_binding_id"],
            )
        except Exception:
            cancelled = False
        st.session_state["response"] = None
        st.session_state["last_query"] = ""
        _rotate_resume_state()
        if cancelled:
            st.info(
                "Clarification cancelled. The initial query ran, but no "
                "follow-up resume or workbook commit was performed."
            )
        else:
            st.warning(
                "Could not confirm cancellation of the pending clarification. "
                "No follow-up resume or workbook commit was performed."
            )
        return

    try:
        workbook_path = prepare_workbook(
            uploaded.getvalue(),
            uploaded.name,
            st.session_state["workspace"],
        )
        answer = build_clarification_answer(descriptor, value)
        with st.spinner("Resuming the offline pipeline..."):
            result = run_assistant(
                request["query"],
                workbook_path,
                write_policy=request["write_policy"],
                header_config=request["header_config"],
                session_id=descriptor.session_id,
                config=config,
                clarification_answer=answer,
                resume_store=st.session_state["resume_store"],
                binding_id=descriptor.binding_id,
            )
        st.session_state["response"] = result
        st.session_state["last_query"] = request["query"]
    except (FrontendError, ValueError, OSError) as exc:
        st.error(str(exc))
    except Exception:  # pragma: no cover - defensive UI guard
        st.error("The clarification could not be resumed.")
    finally:
        _clear_pending_answer()


def main() -> None:
    st.set_page_config(
        page_title="Excel Assistant",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    _inject_studio_styles()
    _ensure_state()
    config = load_config()

    with st.container(border=True):
        st.markdown(
            '<div class="studio-eyebrow">Insights Studio</div>',
            unsafe_allow_html=True,
        )
        st.title("Excel Assistant")
        st.markdown(
            '<p class="studio-subtitle">Offline natural-language analysis and '
            "safe workbook writing. Values come from the backend's independent "
            "computation, not from Excel.</p>",
            unsafe_allow_html=True,
        )
        st.markdown(
            '<div class="studio-pills">'
            '<span class="studio-pill">Offline-first</span>'
            '<span class="studio-pill">Rules-first</span>'
            '<span class="studio-pill">ValidatedPlan authority</span>'
            '<span class="studio-pill">Local temp workspace</span>'
            "</div>",
            unsafe_allow_html=True,
        )

    options = write_policy_options()
    option_labels = [option.label for option in options]
    option_values = [option.value for option in options]

    with st.sidebar:
        st.markdown(
            '<div class="studio-eyebrow">Workspace</div>',
            unsafe_allow_html=True,
        )
        with st.container(border=True):
            st.subheader("Workbook")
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

        with st.container(border=True):
            st.subheader("Write policy")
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

        with st.container(border=True):
            st.caption(f"Session: `{st.session_state['session_id']}`")
            st.caption(
                "The assistant pipeline runs offline; this app adds no outbound "
                "network calls."
            )
            st.button(
                "Clear result",
                key="clear_result",
                on_click=_clear_result,
                width="stretch",
            )

    with st.container(border=True):
        _section_label("Query workspace")
        query_col, action_col = st.columns(
            [3, 1],
            gap="large",
            vertical_alignment="bottom",
        )
        with query_col:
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
        with action_col:
            run_clicked = st.button(
                "Run query",
                type="primary",
                key="run_query",
                on_click=_claim_new_query,
                width="stretch",
            )
            st.markdown(
                '<div class="studio-hint">One validated backend call per run.</div>',
                unsafe_allow_html=True,
            )

    if run_clicked:
        if uploaded is None:
            st.error("Upload an .xlsx or .xlsm workbook first.")
        elif not query.strip():
            st.error("Enter a query first.")
        else:
            _rotate_resume_state()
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
                        resume_store=st.session_state["resume_store"],
                        binding_id=st.session_state["resume_binding_id"],
                    )
                st.session_state["response"] = response
                st.session_state["last_query"] = query.strip()
                descriptor = resume_descriptor(response)
                if descriptor is None:
                    _clear_pending_answer()
                else:
                    st.session_state["pending_descriptor"] = descriptor
                    st.session_state["resume_request"] = {
                        "query": query.strip(),
                        "write_policy": policy,
                        "header_config": header_config,
                    }
            except FrontendError as exc:
                st.session_state["response"] = None
                st.error(str(exc))
            except ValueError as exc:
                st.session_state["response"] = None
                st.error(f"Invalid workbook options: {exc}")
            except OSError as exc:
                st.session_state["response"] = None
                st.error(f"Could not prepare the workbook: {exc}")
            except Exception:  # pragma: no cover - defensive UI guard
                st.session_state["response"] = None
                _rotate_resume_state()
                st.error("The query failed unexpectedly.")

    st.session_state["new_query_claimed"] = False
    if not run_clicked:
        submission = st.session_state.pop("pending_submission", None)
        if submission is not None and not st.session_state["resume_in_flight"]:
            st.session_state["resume_in_flight"] = True
            try:
                _submit_pending_answer(config, uploaded, submission)
            finally:
                st.session_state["resume_in_flight"] = False

    response = st.session_state.get("response")
    if isinstance(response, AssistantResponse):
        _render_response(response)
    else:
        with st.container(border=True):
            _section_label("Getting started")
            st.info(
                "Upload a workbook, enter a query, and run it. The backend "
                "returns a value, a table, schema metadata, or a typed rejection."
            )


if __name__ == "__main__":
    main()
