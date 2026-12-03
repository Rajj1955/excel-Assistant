"""Integration coverage for the CLI's CP5 resume contract."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

from excel_assistant.cli import main
from excel_assistant.config import AppConfig, OrchestrationConfig
from excel_assistant.schemas.api import AssistantResponse, ErrorPayload, ResponseStatus
from excel_assistant.schemas.dialogue import QuickReply

pytestmark = pytest.mark.integration

_P1_QUERY = "do not sum salary"
_P2_QUERY = "sum salary"


def _workbook(tmp_path: Path) -> Path:
    path = tmp_path / "book.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["salary", "region"])
    sheet.append([100, "West"])
    sheet.append([70, "East"])
    sheet.append([50, "West"])
    workbook.save(path)
    workbook.close()
    return path


def _config(base: AppConfig, *, threshold: float | None = None) -> AppConfig:
    update: dict[str, Any] = {
        "orchestration": OrchestrationConfig(semantic_enabled=False)
    }
    if threshold is not None:
        update["confidence"] = base.confidence.model_copy(
            update={"intent_threshold": threshold}
        )
    return base.model_copy(update=update)


def _payload(capsys: pytest.CaptureFixture[str]) -> dict[str, Any]:
    captured = capsys.readouterr()
    return json.loads(captured.out)


def test_cli_p1_interactive_resume_commits_and_hides_tokens(
    tmp_path: Path, config: AppConfig, capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _workbook(tmp_path)
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    monkeypatch.setattr("excel_assistant.cli.load_config", lambda: _config(config))

    exit_code = main(
        [
            "run", str(source), _P1_QUERY,
            "--interactive-clarify", "--answer", "confirm",
        ]
    )
    captured = capsys.readouterr()
    payload = json.loads(captured.out)

    assert exit_code == 0
    assert payload["status"] == ResponseStatus.OK.value
    assert payload["data"]["commit"]["status"] == "committed"
    assert payload["data"]["execution"]["value"]["value"] == 220.0
    assert "token" not in captured.out
    assert "ResumeProof" not in captured.out
    assert "reservation_id" not in captured.out
    assert hashlib.sha256(source.read_bytes()).hexdigest() == before


def test_cli_p2_interactive_resume_commits_without_waiver(
    tmp_path: Path, config: AppConfig, capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _workbook(tmp_path)
    monkeypatch.setattr(
        "excel_assistant.cli.load_config",
        lambda: _config(config, threshold=0.99),
    )

    exit_code = main(
        [
            "run", str(source), _P2_QUERY,
            "--interactive-clarify", "--answer", "aggregate",
        ]
    )
    payload = _payload(capsys)

    assert exit_code == 0
    assert payload["status"] == ResponseStatus.OK.value
    assert payload["data"]["commit"]["status"] == "committed"
    assert payload["data"]["context"]["resume"]["waived_warning"] is False


def test_cli_rejects_an_answer_that_was_not_offered(
    tmp_path: Path, config: AppConfig, capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _workbook(tmp_path)
    monkeypatch.setattr("excel_assistant.cli.load_config", lambda: _config(config))

    exit_code = main(
        [
            "run", str(source), _P1_QUERY,
            "--interactive-clarify", "--answer", "sum salary",
        ]
    )
    payload = _payload(capsys)

    assert exit_code == 2
    assert payload["code"] == "validation_error"
    assert "execution" not in payload
    assert "token" not in json.dumps(payload)


def test_cli_cancel_does_not_resume_or_execute(
    tmp_path: Path, config: AppConfig, capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _workbook(tmp_path)
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    monkeypatch.setattr("excel_assistant.cli.load_config", lambda: _config(config))
    import excel_assistant.pipeline as pipeline

    calls: list[dict[str, Any]] = []
    original = pipeline.run_query

    def spy(*args: Any, **kwargs: Any) -> AssistantResponse:
        calls.append({"args": args, "kwargs": kwargs})
        return original(*args, **kwargs)

    monkeypatch.setattr(pipeline, "run_query", spy)

    exit_code = main(
        [
            "run", str(source), _P1_QUERY,
            "--interactive-clarify", "--answer", "cancel",
        ]
    )
    payload = _payload(capsys)

    assert exit_code == 0
    assert payload["cancelled"] is True
    assert payload["message"] == (
        "Clarification cancelled. The initial query ran, but no follow-up "
        "resume or workbook commit was performed."
    )
    assert len(calls) == 1
    assert "clarification_answer" not in calls[0]["kwargs"]
    assert "execution" not in payload
    assert "token" not in json.dumps(payload)
    # No follow-up resume executed and no workbook was committed or rewritten.
    assert hashlib.sha256(source.read_bytes()).hexdigest() == before
    assert list(tmp_path.glob("*_assistant.xlsx")) == []


@pytest.mark.parametrize(
    "code", ["resume_token_error", "resume_epoch_error", "resume_snapshot_error"]
)
def test_cli_reports_resume_failures_without_leaking_tokens(
    tmp_path: Path, capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch, code: str,
) -> None:
    source = _workbook(tmp_path)
    descriptor = {
        "contract_version": 1,
        "session_id": "session",
        "pending_id": "pc_01",
        "token": "secret-token-value",
        "original_query": _P1_QUERY,
        "kind": "confirm_interpretation",
        "allow_free_text": False,
        "binding_id": "cli-binding",
    }
    initial = AssistantResponse(
        session_id="session",
        status=ResponseStatus.CLARIFICATION_REQUIRED,
        message="confirm?",
        data={"context": {"resume": descriptor}, "commit": {"status": "not_committed"}},
        quick_replies=(QuickReply(label="Yes", value="confirm"),),
    )
    failure = AssistantResponse(
        session_id="session",
        status=ResponseStatus.ERROR,
        message="resume failed",
        data={"commit": {"status": "not_committed"}},
        error=ErrorPayload(code=code, message="resume failed"),
    )
    calls: list[dict[str, Any]] = []

    def fake_run(*args: Any, **kwargs: Any) -> AssistantResponse:
        calls.append(kwargs)
        return initial if len(calls) == 1 else failure

    import excel_assistant.pipeline as pipeline

    monkeypatch.setattr(pipeline, "run_query", fake_run)

    exit_code = main(
        [
            "run", str(source), _P1_QUERY,
            "--interactive-clarify", "--answer", "confirm",
        ]
    )
    captured = capsys.readouterr()
    payload = json.loads(captured.out)

    assert exit_code == 2
    assert payload["error"]["code"] == code
    assert len(calls) == 2
    assert "secret-token-value" not in captured.out
    assert "proof" not in captured.out.lower()
    assert "grant" not in captured.out.lower()
