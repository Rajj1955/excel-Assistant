"""CLI tests for the Step 8 end-to-end ``run`` command."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_assistant.cli import _build_parser, main
from excel_assistant.schemas.api import ResponseStatus

pytestmark = pytest.mark.unit


def _workbook(path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Employees"
    worksheet.append(["salary", "region"])
    worksheet.append([100, "West"])
    worksheet.append([50, "East"])
    workbook.save(path)
    workbook.close()


def test_run_command_writes_a_copy_and_prints_the_envelope(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    source = tmp_path / "book.xlsx"
    _workbook(source)

    exit_code = main(["run", str(source), "sum salary where region is West"])
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == 0
    assert payload["status"] == ResponseStatus.OK.value
    assert payload["data"]["execution"]["status"] == "ok"
    assert payload["data"]["execution"]["value"]["value"] == 100.0
    assert Path(payload["data"]["execution"]["output_path"]).exists()
    assert payload["data"]["execution"]["write_policy"] == "copy_only"


def test_run_command_reports_unsupported_without_error_exit(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    source = tmp_path / "book.xlsx"
    _workbook(source)

    exit_code = main(["run", str(source), "draw a chart of revenue"])
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == 0
    assert payload["status"] == ResponseStatus.UNSUPPORTED.value
    assert payload["unsupported"]["required_phase"] == 3
    assert "execution" not in payload["data"]


def test_run_command_rejects_invalid_sample_limit(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    source = tmp_path / "book.xlsx"
    _workbook(source)

    exit_code = main(["run", str(source), "sum salary", "--sample-limit", "0"])
    payload = json.loads(capsys.readouterr().out)

    assert exit_code == 2
    assert payload["code"] == "validation_error"
    assert "sample_limit" in payload["message"]


def test_run_parser_registers_header_and_policy_overrides() -> None:
    parsed = _build_parser().parse_args(
        [
            "run",
            "book.xlsx",
            "sum salary",
            "--session-id",
            "s-1",
            "--write-policy",
            "in_place_with_backup",
            "--header-start",
            "2",
            "--header-rows",
            "2",
            "--header-mode",
            "multi_row_flat",
            "--no-fill-forward",
        ]
    )

    assert parsed.command == "run"
    assert parsed.workbook == "book.xlsx"
    assert parsed.query == "sum salary"
    assert parsed.session_id == "s-1"
    assert parsed.write_policy == "in_place_with_backup"
    assert parsed.header_start == 2
    assert parsed.header_rows == 2
    assert parsed.header_mode == "multi_row_flat"
    assert parsed.no_fill_forward is True
    assert parsed.interactive_clarify is False
    assert parsed.answer is None


def test_run_parser_registers_interactive_clarify_arguments() -> None:
    parsed = _build_parser().parse_args(
        [
            "run",
            "book.xlsx",
            "do not sum salary",
            "--interactive-clarify",
            "--answer",
            "confirm",
        ]
    )

    assert parsed.interactive_clarify is True
    assert parsed.answer == "confirm"
