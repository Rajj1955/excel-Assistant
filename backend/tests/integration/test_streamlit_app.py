"""Streamlit AppTest integration coverage for the Step 9 frontend."""

from __future__ import annotations

import sys
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook

streamlit = pytest.importorskip("streamlit")
from streamlit.testing.v1 import AppTest

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import frontend.service as service
from excel_assistant.schemas.api import AssistantResponse, ResponseStatus

pytestmark = pytest.mark.integration

FRONTEND_APP = REPO_ROOT / "frontend" / "app.py"
XLSX_MIME = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
XLSM_MIME = "application/vnd.ms-excel.sheet.macroEnabled.12"


def _workbook_bytes() -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Employees"
    worksheet.append(["salary", "region"])
    worksheet.append([100, "West"])
    worksheet.append([70, "East"])
    worksheet.append([50, "West"])
    buffer = BytesIO()
    workbook.save(buffer)
    workbook.close()
    return buffer.getvalue()


def _app() -> AppTest:
    return AppTest.from_file(str(FRONTEND_APP), default_timeout=60)


def test_app_renders_the_upload_and_query_controls() -> None:
    app = _app()
    app.run()

    assert not app.exception
    assert len(app.file_uploader) == 1
    assert len(app.text_area) == 1
    assert app.button(key="run_query").label == "Run query"
    assert app.title[0].value == "Excel Assistant"


def test_app_runs_a_query_from_an_uploaded_workbook(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    assert not app.exception

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("sum salary")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.OK
    assert response.data["execution"]["value"]["value"] == 220.0
    assert app.metric[0].value == "220"
    assert len(app.download_button) == 1


def test_app_surfaces_a_planning_rejection(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    assert not app.exception

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("sum salary sorted by region")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "planning_rejected"
    assert len(app.download_button) == 0
    assert app.error
    assert response.message in app.error[0].value


def test_app_shows_actionable_quick_replies_without_control_tokens(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    assert not app.exception

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("do not sum salary")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert response.quick_replies

    buttons = [
        button
        for button in app.button
        if button.key is not None and button.key.startswith("quick_reply_")
    ]
    assert [button.label for button in buttons] == [
        reply.label for reply in response.quick_replies
    ]
    assert any("Free-text resume is not supported" in caption.value for caption in app.caption)

    descriptor = response.data["context"]["resume"]
    rendered = "\n".join(
        [item.value for item in app.markdown]
        + [item.value for item in app.caption]
        + [item.value for item in app.code]
        + [item.value for item in app.json]
    )
    assert descriptor["token"] not in rendered
    assert app.text_area(key="query_text").value == "do not sum salary"

    # The control tokens must never be submitted as a query by the UI.
    assert response.quick_replies[0].value not in app.text_area(key="query_text").value


def test_app_reports_an_unsupported_operation(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    assert not app.exception

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("draw a chart of revenue")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.required_phase == 3
    assert app.warning
    assert response.message in app.warning[0].value


def test_app_renders_a_sorted_table(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    assert not app.exception

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("sort employees by salary descending")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.OK

    tables = [item.value for item in app.dataframe]
    assert any(
        table.shape == (3, 2)
        and list(table.columns) == ["salary", "region"]
        and int(table.iloc[0]["salary"]) == 100
        for table in tables
    )


def test_app_renders_schema_columns(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    assert not app.exception

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("what columns are in this workbook")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.OK

    tables = [item.value for item in app.dataframe]
    assert any("header_path" in table.columns for table in tables)
    assert any(
        "header" in table.columns and "salary" in table["header"].values
        for table in tables
    )


def test_app_rejects_an_unsupported_upload(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    assert not app.exception

    app.file_uploader[0].upload("notes.txt", b"not a workbook", "text/plain")
    app.text_area(key="query_text").set_value("sum salary")
    app.button(key="run_query").click()
    app.run()

    # Streamlit's uploader enforces the declared type before app code sees it.
    assert any("Invalid file extension" in error.message for error in app.exception)
    assert app.session_state.get("response") is None
    assert len(app.download_button) == 0


def test_app_rejects_an_empty_upload(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()

    app.file_uploader[0].upload("partial.xlsx", b"", XLSX_MIME)
    app.text_area(key="query_text").set_value("sum salary")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    assert app.session_state.get("response") is None
    assert any("empty" in error.value for error in app.error)
    assert len(app.download_button) == 0


def test_app_rejects_an_oversized_upload(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    monkeypatch.setattr(service, "MAX_UPLOAD_BYTES", 16)
    app = _app()
    app.run()

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("sum salary")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    assert app.session_state.get("response") is None
    assert any("exceeds" in error.value for error in app.error)
    assert len(app.download_button) == 0


def test_app_runs_a_query_from_a_macro_enabled_upload(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    assert not app.exception

    app.file_uploader[0].upload("macro_book.xlsm", _workbook_bytes(), XLSM_MIME)
    app.text_area(key="query_text").set_value("sum salary")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.OK
    assert response.data["execution"]["value"]["value"] == 220.0
    assert len(app.download_button) == 1


def _quick_reply_buttons(app: AppTest) -> list:
    return [
        button
        for button in app.button
        if button.key is not None and button.key.startswith("quick_reply_")
    ]


def test_app_resumes_p1_quick_reply_and_renders_committed(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("do not sum salary")
    app.button(key="run_query").click()
    app.run()

    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    token = response.data["context"]["resume"]["token"]
    buttons = _quick_reply_buttons(app)
    assert [button.label for button in buttons] == ["Yes, run it", "No, cancel"]

    buttons[0].click()
    app.run()

    resumed = app.session_state.get("response")
    assert resumed is not None
    assert resumed.status is ResponseStatus.OK
    assert resumed.data["commit"]["status"] == "committed"
    assert app.session_state.get("pending_descriptor") is None
    assert app.session_state.get("pending_submission") is None
    assert not _quick_reply_buttons(app)
    rendered = "\n".join(
        [item.value for item in app.caption]
        + [item.value for item in app.code]
        + [item.value for item in app.json]
    )
    assert token not in rendered
    assert "committed" in rendered


def test_app_preserves_a_pending_answer_across_reruns(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("do not sum salary")
    app.button(key="run_query").click()
    app.run()

    before = app.session_state.get("pending_descriptor")
    assert before is not None
    app.run()
    assert app.session_state.get("pending_descriptor") == before
    assert len(_quick_reply_buttons(app)) == 2


def test_app_cancel_clears_the_pending_clarification(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    calls: list[dict[str, object]] = []
    original_runner = service.run_assistant

    def spy(*args: object, **kwargs: object) -> object:
        calls.append({"args": args, "kwargs": kwargs})
        return original_runner(*args, **kwargs)

    monkeypatch.setattr(service, "run_assistant", spy)
    app = _app()
    app.run()
    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("do not sum salary")
    app.button(key="run_query").click()
    app.run()

    descriptor = app.session_state.get("pending_descriptor")
    assert descriptor is not None
    token = descriptor.token
    store = app.session_state.get("resume_store")
    workspace = Path(app.session_state["workspace"])
    assert store is not None
    assert sorted(path.name for path in workspace.iterdir()) == ["book.xlsx"]

    buttons = _quick_reply_buttons(app)
    buttons[1].click()
    app.run()

    assert app.session_state.get("response") is None
    assert app.session_state.get("pending_descriptor") is None
    # The exact server-side pending entry is gone, not merely UI state.
    assert store.pending_count() == 0
    assert app.session_state.get("resume_store") is not store
    assert any(
        "Clarification cancelled" in info.value and "no follow-up resume" in info.value
        for info in app.info
    )
    assert any(
        info.value
        == (
            "Clarification cancelled. The initial query ran, but no "
            "follow-up resume or workbook commit was performed."
        )
        for info in app.info
    )
    # No follow-up resume call and no workbook commit artifact was produced.
    assert len(calls) == 1
    assert "clarification_answer" not in calls[0]["kwargs"]
    assert sorted(path.name for path in workspace.iterdir()) == ["book.xlsx"]
    rendered = "\n".join(
        [item.value for item in app.info]
        + [item.value for item in app.caption]
        + [item.value for item in app.code]
        + [item.value for item in app.json]
    )
    assert token not in rendered


def test_app_reports_unconfirmed_cancellation(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    monkeypatch.setattr(service, "cancel_clarification", lambda *args, **kwargs: False)
    app = _app()
    app.run()
    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("do not sum salary")
    app.button(key="run_query").click()
    app.run()

    descriptor = app.session_state.get("pending_descriptor")
    assert descriptor is not None
    token = descriptor.token
    _quick_reply_buttons(app)[1].click()
    app.run()

    assert app.session_state.get("response") is None
    assert app.session_state.get("pending_descriptor") is None
    assert any(
        "Could not confirm cancellation" in warning.value
        for warning in app.warning
    )
    assert not any("Clarification cancelled" in info.value for info in app.info)
    rendered = "\n".join(
        [item.value for item in app.warning]
        + [item.value for item in app.info]
        + [item.value for item in app.caption]
        + [item.value for item in app.code]
        + [item.value for item in app.json]
    )
    assert token not in rendered


def test_app_success_renderer_redacts_authority_material(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    response = AssistantResponse(
        session_id="streamlit-redaction",
        status=ResponseStatus.OK,
        message="ok",
        data={
            "token": "secret-token-value",
            "nested": {"reservation_id": "private-reservation-id"},
            "status": "ok",
        },
    )
    monkeypatch.setattr(service, "run_assistant", lambda *args, **kwargs: response)
    app = _app()
    app.run()
    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("sum salary")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    rendered = "\n".join(item.value for item in app.json)
    assert "secret-token-value" not in rendered
    assert "private-reservation-id" not in rendered
    assert "[redacted]" in rendered


def test_app_invalidated_pending_answer_reports_an_error(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()
    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("do not sum salary")
    app.button(key="run_query").click()
    app.run()

    store = app.session_state.get("resume_store")
    session_id = app.session_state.get("session_id")
    store.invalidate_session(session_id)
    _quick_reply_buttons(app)[0].click()
    app.run()

    response = app.session_state.get("response")
    assert response is not None
    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert "resume" in response.error.code
    assert app.session_state.get("pending_descriptor") is None


@pytest.mark.parametrize(
    "status", ["not_committed", "committed", "committed_unverified"]
)
def test_app_renders_exact_backend_commit_status(
    monkeypatch: pytest.MonkeyPatch, status: str
) -> None:
    from excel_assistant.schemas.api import AssistantResponse, ResponseStatus

    def runner(*args: object, **kwargs: object) -> AssistantResponse:
        return AssistantResponse(
            session_id="streamlit",
            status=ResponseStatus.OK,
            message="backend result",
            data={"commit": {"status": status}},
        )

    monkeypatch.setattr(service, "run_assistant", runner)
    app = _app()
    app.run()
    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("sum salary")
    app.button(key="run_query").click()
    app.run()

    assert not app.exception
    assert any(status in caption.value for caption in app.caption)


def test_app_clears_a_previous_result_when_the_upload_changes(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_SEMANTIC_ENABLED", "false")
    app = _app()
    app.run()

    app.file_uploader[0].upload("book.xlsx", _workbook_bytes(), XLSX_MIME)
    app.text_area(key="query_text").set_value("sum salary")
    app.button(key="run_query").click()
    app.run()
    assert app.session_state.get("response") is not None

    app.file_uploader[0].upload("replacement.xlsx", _workbook_bytes(), XLSX_MIME)
    app.run()

    assert not app.exception
    assert app.session_state.get("response") is None
    assert len(app.download_button) == 0
