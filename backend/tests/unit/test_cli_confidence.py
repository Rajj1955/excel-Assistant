"""CLI tests for the Step 5 confidence orchestration commands."""

from __future__ import annotations

import json

import pytest

from excel_assistant.cli import _build_parser, main

pytestmark = pytest.mark.unit


def test_orchestrate_emits_decision_and_response(capsys) -> None:
    exit_code = main(["orchestrate", "what columns are in the workbook"])
    captured = capsys.readouterr()

    assert exit_code == 0
    payload = json.loads(captured.out)
    assert payload["decision"] == "proceed"
    assert payload["band"] == "high"
    assert payload["source"] == "rules"
    assert payload["intent"] == "schema_query"
    assert payload["model_prediction"] is None
    assert payload["response"]["status"] == "ok"
    assert "semantic fallback was not consulted" in payload["reasons"][0]


def test_orchestrate_rejects_future_phase(capsys) -> None:
    exit_code = main(["orchestrate", "draw a chart of revenue"])
    captured = capsys.readouterr()

    assert exit_code == 0
    payload = json.loads(captured.out)
    assert payload["decision"] == "reject"
    assert payload["band"] == "unsupported"
    assert payload["response"]["status"] == "unsupported"
    assert payload["response"]["unsupported"]["required_phase"] == 3


def test_orchestrate_passes_session_id(capsys) -> None:
    main(["orchestrate", "median salary", "--session-id", "session-42"])
    payload = json.loads(capsys.readouterr().out)
    assert payload["response"]["session_id"] == "session-42"


def test_confidence_commands_are_registered() -> None:
    assert _build_parser().parse_args(["calibrate-confidence"]).command == (
        "calibrate-confidence"
    )
    parsed = _build_parser().parse_args(["orchestrate", "show columns"])
    assert parsed.command == "orchestrate"
    assert parsed.query == "show columns"
    assert parsed.session_id == "session"
