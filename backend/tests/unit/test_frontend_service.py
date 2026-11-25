"""Unit tests for the Step 9 frontend helper layer."""

from __future__ import annotations

import json
import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import frontend.service as service
from excel_assistant.enums import WritePolicy
from excel_assistant.schemas.api import (
    AssistantResponse,
    ErrorPayload,
    ResponseStatus,
    UnsupportedOperation,
)
from excel_assistant.schemas.workbook import HeaderConfig, HeaderMode

pytestmark = pytest.mark.unit


def _response(
    data: dict | None = None,
    *,
    status: ResponseStatus = ResponseStatus.OK,
    message: str = "ok",
) -> AssistantResponse:
    return AssistantResponse(
        session_id="test-session",
        status=status,
        message=message,
        data={} if data is None else data,
    )


def test_prepare_workbook_writes_bytes_into_the_requested_directory(
    tmp_path: Path,
) -> None:
    path = service.prepare_workbook(b"payload", "book.xlsx", tmp_path)

    assert path == tmp_path / "book.xlsx"
    assert path.read_bytes() == b"payload"


def test_prepare_workbook_strips_path_components(tmp_path: Path) -> None:
    path = service.prepare_workbook(b"payload", "../evil name.xlsx", tmp_path)

    assert path == tmp_path / "evil name.xlsx"
    assert path.parent == tmp_path


@pytest.mark.parametrize(
    "name",
    ["book.xls", "book.csv", "book.xlsx.exe", ".xlsx"],
)
def test_prepare_workbook_rejects_unsupported_suffixes(
    tmp_path: Path, name: str
) -> None:
    with pytest.raises(service.FrontendError, match="xlsx"):
        service.prepare_workbook(b"payload", name, tmp_path)


def test_prepare_workbook_rejects_an_empty_payload(tmp_path: Path) -> None:
    with pytest.raises(service.FrontendError, match="empty"):
        service.prepare_workbook(b"", "book.xlsx", tmp_path)


def test_prepare_workbook_rejects_an_oversized_payload(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(service, "MAX_UPLOAD_BYTES", 4)

    with pytest.raises(service.FrontendError, match="exceeds"):
        service.prepare_workbook(b"12345", "book.xlsx", tmp_path)


def test_build_header_config_normalizes_single_and_multi_row_modes() -> None:
    single = service.build_header_config(
        row_count=1,
        mode=HeaderMode.MULTI_ROW_FLAT,
    )
    assert single.mode is HeaderMode.SINGLE

    flat = service.build_header_config(
        row_count=3,
        mode=HeaderMode.SINGLE,
    )
    assert flat.mode is HeaderMode.MULTI_ROW_FLAT

    hierarchical = service.build_header_config(
        row_count=3,
        mode=HeaderMode.MULTI_ROW_HIERARCHICAL,
    )
    assert hierarchical.mode is HeaderMode.MULTI_ROW_HIERARCHICAL


def test_build_header_config_rejects_invalid_row_count() -> None:
    with pytest.raises(service.FrontendError, match="row count"):
        service.build_header_config(row_count=0)


def test_run_assistant_forwards_one_query_to_the_runner(tmp_path: Path) -> None:
    source = tmp_path / "book.xlsx"
    source.write_bytes(b"workbook")
    expected = _response()
    calls: list[tuple[str, Path, dict]] = []
    header_config = HeaderConfig()
    marker = object()

    def runner(query: str, workbook: Path, **kwargs: object) -> AssistantResponse:
        calls.append((query, workbook, kwargs))
        return expected

    result = service.run_assistant(
        "  sum salary  ",
        source,
        write_policy=WritePolicy.COPY_ONLY,
        header_config=header_config,
        session_id="ui-session",
        config=marker,
        runner=runner,
    )

    assert result is expected
    assert len(calls) == 1
    query, workbook, kwargs = calls[0]
    assert query == "sum salary"
    assert workbook == source
    assert kwargs == {
        "write_policy": WritePolicy.COPY_ONLY,
        "header_config": header_config,
        "session_id": "ui-session",
        "config": marker,
    }


def test_run_assistant_rejects_a_blank_query(tmp_path: Path) -> None:
    source = tmp_path / "book.xlsx"
    source.write_bytes(b"workbook")
    called = False

    def runner(*args: object, **kwargs: object) -> AssistantResponse:
        nonlocal called
        called = True
        return _response()

    with pytest.raises(service.FrontendError, match="enter a query"):
        service.run_assistant("   ", source, runner=runner)
    assert called is False


def test_run_assistant_rejects_a_missing_workbook(tmp_path: Path) -> None:
    called = False

    def runner(*args: object, **kwargs: object) -> AssistantResponse:
        nonlocal called
        called = True
        return _response()

    with pytest.raises(service.FrontendError, match="upload a workbook"):
        service.run_assistant("sum salary", tmp_path / "missing.xlsx", runner=runner)
    assert called is False


def test_table_records_returns_column_keyed_rows() -> None:
    response = _response(
        {
            "execution": {
                "table": {
                    "columns": ["salary", "region"],
                    "rows": [[100, "West"], [50, "West"]],
                    "row_count": 2,
                }
            }
        }
    )

    assert service.table_records(response) == [
        {"salary": 100, "region": "West"},
        {"salary": 50, "region": "West"},
    ]


def test_table_records_returns_empty_for_no_execution() -> None:
    assert service.table_records(_response()) == []


def test_value_display_formats_numbers_errors_and_nan() -> None:
    number = _response(
        {"execution": {"value": {"value": 220.0, "engine": "pandas-independent"}}}
    )
    error = _response({"execution": {"value": {"value": None, "error": "#DIV/0!"}}})
    nan = _response({"execution": {"value": {"value": None, "is_nan": True}}})
    raw_nan = _response({"execution": {"value": {"value": float("nan")}}})
    positive_inf = _response({"execution": {"value": {"value": float("inf")}}})
    negative_inf = _response({"execution": {"value": {"value": float("-inf")}}})

    assert service.value_display(number) == "220"
    assert service.value_display(error) == "#DIV/0!"
    assert service.value_display(nan) == "NaN"
    assert service.value_display(raw_nan) == "NaN"
    assert service.value_display(positive_inf) == "Infinity"
    assert service.value_display(negative_inf) == "-Infinity"
    assert service.value_display(_response()) is None


def test_formula_display_returns_the_generated_formula() -> None:
    response = _response(
        {"execution": {"formula": {"formula": "=SUM(A2:A4)"}}}
    )

    assert service.formula_display(response) == "=SUM(A2:A4)"
    assert service.formula_display(_response()) is None


def test_output_attachment_reads_the_generated_workbook(tmp_path: Path) -> None:
    output = tmp_path / "book_assistant.xlsx"
    output.write_bytes(b"generated workbook")
    response = _response({"execution": {"output_path": str(output)}})

    attachment = service.output_attachment(response)

    assert attachment is not None
    assert attachment.filename == "book_assistant.xlsx"
    assert attachment.data == b"generated workbook"
    assert attachment.mime_type.startswith("application/vnd.openxmlformats")


def test_output_attachment_returns_none_without_a_file(tmp_path: Path) -> None:
    response = _response(
        {"execution": {"output_path": str(tmp_path / "missing.xlsx")}}
    )

    assert service.output_attachment(response) is None
    assert service.output_attachment(_response()) is None


def test_output_attachment_returns_none_when_reading_is_denied(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    output = tmp_path / "book_assistant.xlsx"
    output.write_bytes(b"generated workbook")
    response = _response({"execution": {"output_path": str(output)}})

    def denied(self: Path) -> bytes:
        raise PermissionError("workbook is locked")

    monkeypatch.setattr(Path, "read_bytes", denied)

    assert service.output_attachment(response) is None


def test_schema_columns_extracts_column_metadata() -> None:
    response = _response(
        {"columns": [{"sheet": "Employees", "letter": "A", "header": "salary"}]}
    )

    assert service.schema_columns(response) == [
        {"sheet": "Employees", "letter": "A", "header": "salary"}
    ]
    assert service.schema_columns(_response()) == []


def test_response_json_is_strict_and_complete() -> None:
    response = _response({"execution": {"value": {"value": 220.0}}})

    payload = json.loads(service.response_json(response))

    assert payload["session_id"] == "test-session"
    assert payload["status"] == "ok"
    assert payload["data"]["execution"]["value"]["value"] == 220.0

    # Pydantic's JSON mode already maps NaN to null inside the envelope.
    nan_response = _response({"value": float("nan")})
    assert json.loads(service.response_json(nan_response))["data"]["value"] is None

    # A raw non-finite float still cannot escape through the serializer.
    class _RawEnvelope:
        def model_dump(self, *, mode: str) -> dict:
            assert mode == "json"
            return {"data": {"value": float("nan")}}

    with pytest.raises(ValueError):
        service.response_json(_RawEnvelope())  # type: ignore[arg-type]


def test_write_policy_options_exclude_unconditional_in_place() -> None:
    values = {option.value for option in service.write_policy_options()}

    assert values == {
        WritePolicy.COPY_ONLY,
        WritePolicy.IN_PLACE_WITH_BACKUP,
    }
    assert WritePolicy.IN_PLACE not in values


@pytest.mark.parametrize(
    ("status", "label"),
    [
        (ResponseStatus.OK, "Success"),
        (ResponseStatus.CLARIFICATION_REQUIRED, "Clarification required"),
        (ResponseStatus.UNSUPPORTED, "Unsupported"),
        (ResponseStatus.ERROR, "Error"),
    ],
)
def test_status_label_covers_every_response_status(
    status: ResponseStatus, label: str
) -> None:
    if status is ResponseStatus.OK:
        response = _response(status=status, message="message")
    elif status is ResponseStatus.CLARIFICATION_REQUIRED:
        response = AssistantResponse(
            session_id="test-session",
            status=status,
            message="message",
            allow_free_text=True,
        )
    elif status is ResponseStatus.UNSUPPORTED:
        response = AssistantResponse(
            session_id="test-session",
            status=status,
            message="message",
            unsupported=UnsupportedOperation(
                operation="test",
                required_phase=2,
                message="message",
            ),
        )
    else:
        response = AssistantResponse(
            session_id="test-session",
            status=status,
            message="message",
            error=ErrorPayload(code="test", message="message"),
        )

    assert service.status_label(response) == label


def test_status_labels_cover_every_response_status() -> None:
    assert set(service._STATUS_LABELS) == set(ResponseStatus)
