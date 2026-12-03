"""Pure helpers for the Step 9 Streamlit frontend.

This module deliberately contains no Streamlit calls. It prepares uploaded
bytes for the existing pipeline, invokes ``run_query`` exactly once per user
submission, and projects the shared ``AssistantResponse`` envelope into simple
values the UI can render. It never interprets, plans, validates or executes a
query itself.
"""

from __future__ import annotations

import json
import math
import re
import tempfile
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

from pydantic import ValidationError

from excel_assistant.enums import WritePolicy
from excel_assistant.pipeline import (
    cancel_clarification as backend_cancel_clarification,
    run_query,
)
from excel_assistant.resume_store import ResumeStore
from excel_assistant.schemas.api import (
    AssistantResponse,
    ResponseStatus,
    redacted_payload,
    redacted_response_payload,
)
from excel_assistant.schemas.dialogue import ClarificationAnswer, ResumeDescriptor
from excel_assistant.schemas.workbook import HeaderConfig, HeaderMode

Runner = Callable[..., AssistantResponse]

MAX_UPLOAD_BYTES = 50 * 1024 * 1024
_SUPPORTED_SUFFIXES = frozenset({".xlsx", ".xlsm"})
_MIME_TYPES = {
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xlsm": "application/vnd.ms-excel.sheet.macroEnabled.12",
}
_UNSAFE_FILENAME = re.compile(r"[^A-Za-z0-9._ -]+")
_STATUS_LABELS = {
    ResponseStatus.OK: "Success",
    ResponseStatus.CLARIFICATION_REQUIRED: "Clarification required",
    ResponseStatus.UNSUPPORTED: "Unsupported",
    ResponseStatus.ERROR: "Error",
}
_COMMIT_STATUS_LABELS = {
    "reserved": "Commit reserved; publication is still pending (reserved)",
    "not_committed": "No workbook was committed (not_committed)",
    "committed": "Workbook committed (committed)",
    "committed_unverified": (
        "Workbook may have changed; completion could not be verified "
        "(committed_unverified)"
    ),
}


class FrontendError(ValueError):
    """A user-facing validation error raised before ``run_query`` is called."""


@dataclass(frozen=True)
class DownloadAttachment:
    """A generated workbook ready for ``st.download_button``."""

    filename: str
    data: bytes
    mime_type: str


@dataclass(frozen=True)
class WritePolicyOption:
    """One write policy offered by the UI."""

    label: str
    value: WritePolicy


def new_workspace() -> Path:
    """Create an isolated temporary directory for uploaded workbooks."""

    return Path(tempfile.mkdtemp(prefix="excel_assistant_ui_"))


def new_resume_store() -> ResumeStore:
    """Create a process-local store for one UI session's pending answers.

    The frontend only passes this backend object to ``run_query``. It never
    calls ``create``, ``consume`` or any validation method on the store itself.
    """

    return ResumeStore()


def resume_descriptor(
    response: AssistantResponse,
) -> ResumeDescriptor | None:
    """Read the CP5 descriptor from a response without trusting extra fields."""

    context = response.data.get("context")
    if not isinstance(context, Mapping):
        return None
    descriptor = context.get("resume")
    if not isinstance(descriptor, Mapping):
        return None
    try:
        return ResumeDescriptor.model_validate(dict(descriptor))
    except (TypeError, ValueError, ValidationError):
        return None


def build_clarification_answer(
    descriptor: ResumeDescriptor,
    value: str,
) -> ClarificationAnswer:
    """Build the only answer shape the frontend is allowed to submit."""

    if not isinstance(value, str) or not value:
        raise FrontendError("a quick-reply value is required")
    return ClarificationAnswer(
        session_id=descriptor.session_id,
        pending_id=descriptor.pending_id,
        token=descriptor.token,
        value=value,
        source="quick_reply",
        binding_id=descriptor.binding_id,
    )


def cancel_clarification(
    descriptor: ResumeDescriptor,
    resume_store: ResumeStore,
    binding_id: str | None = None,
) -> bool:
    """Cancel one pending clarification through the public backend facade.

    The frontend passes the backend store object through unchanged and never
    calls a store method itself.
    """

    if type(descriptor) is not ResumeDescriptor:
        raise FrontendError("a validated clarification descriptor is required")
    return backend_cancel_clarification(
        descriptor=descriptor,
        resume_store=resume_store,
        binding_id=binding_id,
    )


def commit_status(response: AssistantResponse) -> str | None:
    """Return the exact backend commit status, when one was emitted."""

    raw = response.data.get("commit")
    if not isinstance(raw, Mapping):
        return None
    status = raw.get("status")
    return str(status) if isinstance(status, str) and status else None


def commit_status_label(status: str) -> str:
    """Render a backend commit status without claiming unverified success."""

    if status in _COMMIT_STATUS_LABELS:
        return _COMMIT_STATUS_LABELS[status]
    return f"Backend commit status: {status}"


def safe_response_json(response: AssistantResponse) -> str:
    """Serialize an envelope for UI diagnostics with authority material redacted."""

    return json.dumps(
        redacted_response_payload(response),
        ensure_ascii=False,
        indent=2,
        allow_nan=False,
    )


def safe_json(payload: Any) -> str:
    """Serialize arbitrary error details after recursive authority redaction."""

    return json.dumps(
        redacted_payload(payload),
        ensure_ascii=False,
        indent=2,
        allow_nan=False,
    )


def safe_details(payload: Any) -> dict[str, Any]:
    """Return a redacted mapping suitable for ``st.json`` diagnostics."""

    redacted = redacted_payload(payload)
    return redacted if isinstance(redacted, dict) else {"value": redacted}


def safe_error_details(error: Any) -> dict[str, Any]:
    """Return an error payload's details with authority material redacted."""

    details = getattr(error, "details", None)
    return safe_details(details if isinstance(details, dict) else {})


def safe_filename(name: str) -> str:
    """Return a conservative basename with an allowed workbook suffix."""

    raw = Path(name or "").name.strip()
    if not raw:
        raise FrontendError("the uploaded file has no name")

    cleaned = _UNSAFE_FILENAME.sub("_", raw).strip(" .")
    suffix = Path(cleaned).suffix.lower()
    if suffix not in _SUPPORTED_SUFFIXES:
        raise FrontendError("upload an .xlsx or .xlsm workbook")

    stem = Path(cleaned).stem.strip(" .")
    if not stem:
        raise FrontendError("the uploaded file has no usable name")
    return f"{stem}{suffix}"


def prepare_workbook(
    data: bytes,
    filename: str,
    directory: str | Path | None = None,
) -> Path:
    """Write uploaded bytes into a temporary workspace and return the path."""

    if not data:
        raise FrontendError("the uploaded workbook is empty")
    if len(data) > MAX_UPLOAD_BYTES:
        raise FrontendError(
            f"the uploaded workbook exceeds the {MAX_UPLOAD_BYTES} byte limit"
        )

    target_dir = (
        Path(directory) if directory is not None else new_workspace()
    )
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / safe_filename(filename)
    target.write_bytes(data)
    return target


def build_header_config(
    *,
    start_row: int = 1,
    row_count: int = 1,
    mode: HeaderMode | str = HeaderMode.SINGLE,
    fill_forward_merged: bool = True,
) -> HeaderConfig:
    """Normalize UI header choices into the backend ``HeaderConfig``."""

    if start_row < 1:
        raise FrontendError("the header start row must be at least 1")
    if not 1 <= row_count <= 20:
        raise FrontendError("the header row count must be between 1 and 20")

    resolved_mode = HeaderMode(mode) if isinstance(mode, str) else mode
    if row_count == 1:
        resolved_mode = HeaderMode.SINGLE
    elif resolved_mode is HeaderMode.SINGLE:
        resolved_mode = HeaderMode.MULTI_ROW_FLAT

    return HeaderConfig(
        start_row=start_row,
        row_count=row_count,
        mode=resolved_mode,
        fill_forward_merged=fill_forward_merged,
    )


def run_assistant(
    query: str,
    workbook: str | Path,
    *,
    write_policy: WritePolicy | str | None = None,
    header_config: HeaderConfig | None = None,
    session_id: str = "streamlit",
    config: Any = None,
    clarification_answer: ClarificationAnswer | None = None,
    resume_store: ResumeStore | None = None,
    binding_id: str | None = None,
    runner: Runner | None = None,
) -> AssistantResponse:
    """Invoke the public pipeline once for one UI submission.

    Resume arguments are opt-in and are never authority material: the store is
    a backend object, the binding is an opaque upload id, and the answer is
    built only from server-provided descriptor fields. ``runner`` exists only
    for tests; production calls use the real
    :func:`excel_assistant.pipeline.run_query`.
    """

    text = (query or "").strip()
    if not text:
        raise FrontendError("enter a query before running")

    path = Path(workbook)
    if not path.is_file():
        raise FrontendError("upload a workbook before running")

    kwargs: dict[str, Any] = {
        "write_policy": write_policy,
        "header_config": header_config,
        "session_id": session_id,
        "config": config,
    }
    if resume_store is not None:
        kwargs["resume_store"] = resume_store
    if clarification_answer is not None:
        kwargs["clarification_answer"] = clarification_answer
    if binding_id is not None:
        kwargs["binding_id"] = binding_id

    active_runner = runner or run_query
    return active_runner(text, path, **kwargs)


def write_policy_options() -> tuple[WritePolicyOption, ...]:
    """Return the safe policies exposed by the UI.

    Unconditional in-place overwrite is intentionally not offered by the UI.
    Uploaded bytes are always written to a temporary workspace, so even the
    backup policy operates on the temporary copy and never on the local
    original.
    """

    return (
        WritePolicyOption(
            "Create a new output workbook (recommended)",
            WritePolicy.COPY_ONLY,
        ),
        WritePolicyOption(
            "Update the temporary copy and keep a backup",
            WritePolicy.IN_PLACE_WITH_BACKUP,
        ),
    )


def status_label(response: AssistantResponse) -> str:
    """Return a short human label for a response status."""

    return _STATUS_LABELS[response.status]


def execution_data(
    response: AssistantResponse,
) -> Mapping[str, Any] | None:
    """Return the execution payload when one is present."""

    execution = response.data.get("execution")
    return execution if isinstance(execution, Mapping) else None


def formula_display(response: AssistantResponse) -> str | None:
    """Return the generated formula string, if any."""

    execution = execution_data(response)
    if execution is None:
        return None
    formula = execution.get("formula")
    if not isinstance(formula, Mapping):
        return None
    value = formula.get("formula")
    return str(value) if value else None


def value_display(response: AssistantResponse) -> str | None:
    """Return a display-ready independent value, if any."""

    execution = execution_data(response)
    if execution is None:
        return None
    value = execution.get("value")
    if not isinstance(value, Mapping):
        return None
    if value.get("error"):
        return str(value["error"])
    if value.get("is_nan"):
        return "NaN"

    raw = value.get("value")
    if raw is None:
        return "—"
    if isinstance(raw, bool):
        return "TRUE" if raw else "FALSE"
    if isinstance(raw, float):
        if math.isnan(raw):
            return "NaN"
        if math.isinf(raw):
            return "Infinity" if raw > 0 else "-Infinity"
        return f"{raw:,.6g}"
    if isinstance(raw, int):
        return f"{raw:,}"
    return str(raw)


def table_records(response: AssistantResponse) -> list[dict[str, Any]]:
    """Convert a table payload into column-keyed records for ``st.dataframe``."""

    execution = execution_data(response)
    if execution is None:
        return []
    table = execution.get("table")
    if not isinstance(table, Mapping):
        return []

    columns = table.get("columns")
    rows = table.get("rows")
    if not isinstance(columns, (list, tuple)) or not isinstance(rows, list):
        return []

    records: list[dict[str, Any]] = []
    for row in rows:
        if isinstance(row, (list, tuple)):
            records.append(dict(zip(columns, row, strict=False)))
    return records


def schema_columns(response: AssistantResponse) -> list[dict[str, Any]]:
    """Return the column metadata attached to a schema-query response."""

    columns = response.data.get("columns")
    if not isinstance(columns, list):
        return []
    return [dict(item) for item in columns if isinstance(item, Mapping)]


def output_attachment(
    response: AssistantResponse,
) -> DownloadAttachment | None:
    """Read the generated workbook for a download button, if it is readable."""

    execution = execution_data(response)
    if execution is None:
        return None
    raw_path = execution.get("output_path")
    if not raw_path:
        return None

    path = Path(str(raw_path))
    if not path.is_file():
        return None
    try:
        data = path.read_bytes()
    except OSError:
        return None
    mime_type = _MIME_TYPES.get(path.suffix.lower(), "application/octet-stream")
    return DownloadAttachment(path.name, data, mime_type)


def response_json(response: AssistantResponse) -> str:
    """Serialize an envelope with strict JSON (no NaN or Infinity)."""

    return json.dumps(
        response.model_dump(mode="json"),
        ensure_ascii=False,
        indent=2,
        allow_nan=False,
    )


__all__ = [
    "DownloadAttachment",
    "FrontendError",
    "MAX_UPLOAD_BYTES",
    "WritePolicyOption",
    "build_header_config",
    "build_clarification_answer",
    "cancel_clarification",
    "commit_status",
    "commit_status_label",
    "execution_data",
    "formula_display",
    "new_resume_store",
    "new_workspace",
    "output_attachment",
    "prepare_workbook",
    "response_json",
    "resume_descriptor",
    "run_assistant",
    "safe_details",
    "safe_error_details",
    "safe_filename",
    "safe_json",
    "safe_response_json",
    "schema_columns",
    "status_label",
    "table_records",
    "value_display",
    "write_policy_options",
]
