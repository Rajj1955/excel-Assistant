"""Focused error-cell schema inference evidence for Phase 2 lookups."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

import excel_assistant.pipeline as pipeline
from excel_assistant.config import AppConfig, OrchestrationConfig, PhaseConfig
from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import ResponseStatus
from excel_assistant.schemas.workbook import ColumnType
from excel_assistant.workbook import load_workbook_schema

pytestmark = pytest.mark.integration

_VLOOKUP_QUERY = "vlookup salary for employee 101 by employee id in Employees"


def _config(config: AppConfig, phase: int) -> AppConfig:
    return config.model_copy(
        update={
            "phase": PhaseConfig(current_phase=phase),
            "orchestration": OrchestrationConfig(semantic_enabled=False),
        }
    )


def _workbook(
    path: Path,
    rows: tuple[tuple[object, object, object], ...],
) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["employee id", "salary", "department"])
    for row in rows:
        sheet.append(list(row))
    workbook.save(path)
    workbook.close()
    return path


def _return_column(path: Path) -> tuple[ColumnType, tuple[Any, ...]]:
    sheet = load_workbook_schema(str(path)).sheets[0]
    column = sheet.column_by_letter("B")
    assert column is not None
    return column.data_type, column.samples


def _warning_codes(path: Path) -> set[str]:
    sheet = load_workbook_schema(str(path)).sheets[0]
    return {warning.code for warning in sheet.warnings}


def test_numeric_error_and_blank_values_infer_numeric_without_losing_errors(
    tmp_path: Path,
) -> None:
    path = _workbook(
        tmp_path / "numeric-error.xlsx",
        (
            (101, 100, "Sales"),
            (102, "#DIV/0!", "West"),
            (103, None, "Ops"),
            (104, 70, "Sales"),
        ),
    )

    data_type, samples = _return_column(path)

    assert data_type is ColumnType.NUMERIC
    assert samples == (100, "#DIV/0!", 70)
    assert "excel-error-values" in _warning_codes(path)
    assert "mixed-data-types" not in _warning_codes(path)


def test_text_error_values_infer_text_without_losing_errors(tmp_path: Path) -> None:
    path = _workbook(
        tmp_path / "text-error.xlsx",
        (
            (101, "Sales", "A"),
            (102, "#N/A", "B"),
            (103, "West", "C"),
        ),
    )

    data_type, samples = _return_column(path)

    assert data_type is ColumnType.TEXT
    assert samples == ("Sales", "#N/A", "West")
    assert "excel-error-values" in _warning_codes(path)
    assert "mixed-data-types" not in _warning_codes(path)


def test_all_error_column_stays_unknown(tmp_path: Path) -> None:
    path = _workbook(
        tmp_path / "all-error.xlsx",
        (
            (101, "#DIV/0!", "Sales"),
            (102, "#N/A", "West"),
        ),
    )

    data_type, samples = _return_column(path)

    assert data_type is ColumnType.UNKNOWN
    assert samples == ("#DIV/0!", "#N/A")
    assert "excel-error-values" in _warning_codes(path)
    assert "unknown-data-type" not in _warning_codes(path)


def test_all_error_column_with_blanks_stays_unknown(tmp_path: Path) -> None:
    path = _workbook(
        tmp_path / "all-error-blank.xlsx",
        (
            (101, "#DIV/0!", "Sales"),
            (102, None, "West"),
            (103, "#REF!", "Ops"),
        ),
    )

    data_type, samples = _return_column(path)

    assert data_type is ColumnType.UNKNOWN
    assert samples == ("#DIV/0!", "#REF!")
    assert "excel-error-values" in _warning_codes(path)


@pytest.mark.parametrize(
    ("method", "query"),
    [
        ("vlookup", _VLOOKUP_QUERY),
        ("xlookup", "xlookup salary by employee id for 101 in Employees"),
        ("index_match", "index match salary by employee id for 101 in Employees"),
    ],
)
def test_numeric_error_cell_propagates_for_all_lookup_methods(
    tmp_path: Path,
    config: AppConfig,
    method: str,
    query: str,
) -> None:
    path = _workbook(
        tmp_path / f"{method}-numeric-error.xlsx",
        ((101, "#DIV/0!", "Sales"), (102, 50, "West")),
    )
    assert _return_column(path)[0] is ColumnType.NUMERIC

    response = run_query(query, path, config=_config(config, 2))

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    assert response.data.get("plan_rejection") is None
    errors = list(response.error.details["errors"])
    assert "execution_error: formula validation did not pass" in errors
    assert "independent computation returned #DIV/0!" in errors
    validation = response.data["validation"]
    assert validation["passed"] is False
    assert validation["independent_value"]["error"] == "#DIV/0!"


def test_text_error_cell_propagates_through_run_query(
    tmp_path: Path,
    config: AppConfig,
) -> None:
    path = _workbook(
        tmp_path / "text-error-run.xlsx",
        ((101, "#N/A", "Sales"), (102, "West", "Ops")),
    )
    assert _return_column(path)[0] is ColumnType.TEXT

    response = run_query(_VLOOKUP_QUERY, path, config=_config(config, 2))

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    assert any(
        "independent computation returned #N/A" in item
        for item in response.error.details["errors"]
    )
    assert response.data["validation"]["independent_value"]["error"] == "#N/A"


def test_all_error_return_column_is_rejected_before_execution(
    tmp_path: Path,
    config: AppConfig,
) -> None:
    path = _workbook(
        tmp_path / "all-error-run.xlsx",
        ((101, "#DIV/0!", "Sales"), (102, "#N/A", "West")),
    )
    assert _return_column(path)[0] is ColumnType.UNKNOWN

    response = run_query(_VLOOKUP_QUERY, path, config=_config(config, 2))

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "planning_rejected"
    assert response.data["plan_rejection"] == "invalid-field-type"
    assert "execution" not in response.data


def test_phase_one_lookup_with_error_column_is_rejected_before_workbook_access(
    tmp_path: Path,
    config: AppConfig,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    path = _workbook(
        tmp_path / "phase-one-error.xlsx",
        ((101, "#DIV/0!", "Sales"), (102, 50, "West")),
    )

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("Phase 1 lookup must not reach the workbook layer")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(_VLOOKUP_QUERY, path, config=_config(config, 1))

    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.operation == "lookup"
    assert response.unsupported.required_phase == 2
    assert "execution" not in response.data
