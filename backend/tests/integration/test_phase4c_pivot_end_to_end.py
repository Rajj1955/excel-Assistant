"""Checkpoint 4C: public ``run_query`` static pivot verification."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant.config import (
    AppConfig,
    OrchestrationConfig,
    PhaseConfig,
)
from excel_assistant.enums import WritePolicy
from excel_assistant.execution.writer import resolve_output_path, resolve_pivot_recipe_path
from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import ResponseStatus

pytestmark = pytest.mark.integration

SHEET = "Employees"


def _config(config: AppConfig, *, cap: int | None = None) -> AppConfig:
    phase = PhaseConfig(current_phase=4)
    if cap is not None:
        phase = phase.model_copy(update={"pivot_cell_cap": cap})
    return config.model_copy(
        update={
            "phase": phase,
            "orchestration": OrchestrationConfig(semantic_enabled=False),
        }
    )


def _workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["department", "salary"])
    for row in (("Sales", 100), ("HR", 80), ("Sales", 70)):
        sheet.append(list(row))
    workbook.save(path)
    return path.resolve()


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_run_query_exposes_pivot_artifact_and_writes_summary(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "book.xlsx")
    before = _sha256(source)
    active = _config(config)

    response = run_query(
        "sum salary by department", source, config=active
    )

    assert response.status is ResponseStatus.OK
    execution = response.data["execution"]
    assert execution["formula_written"] is False
    pivot = execution["pivot"]
    assert pivot is not None
    assert pivot["sheet_name"] == active.write.pivot_sheet_name
    assert pivot["anchor_cell"] == active.write.pivot_anchor_cell
    assert pivot["row_count"] == 2
    assert pivot["column_count"] == 2
    assert pivot["cell_count"] == 4
    assert pivot["recipe"]["source_hash"] == before
    assert pivot["recipe"]["output_mode"] == "summary_table"
    assert pivot["recipe"]["value_fields"][0]["function"] == "sum"
    assert len(pivot["recipe_hash"]) == 64
    assert len(pivot["artifact_hash"]) == 64

    output = resolve_output_path(source, active, policy=WritePolicy.COPY_ONLY)
    recipe_path = resolve_pivot_recipe_path(output, active)
    assert pivot["recipe_path"] == str(recipe_path)
    assert output.exists()
    assert recipe_path.exists()
    assert json.loads(recipe_path.read_text(encoding="utf-8"))["artifact_hash"] == (
        pivot["artifact_hash"]
    )

    written = load_workbook(output)
    try:
        helper = written[active.write.pivot_sheet_name]
        assert helper["A1"].value == "department"
        assert helper["B1"].value == "salary_sum"
        assert helper["A2"].value == "Sales"
        assert helper["B2"].value == 170.0
    finally:
        written.close()
    assert _sha256(source) == before


@pytest.mark.parametrize(
    ("query", "status", "marker"),
    [
        (
            "pivot salary by department with recipe only",
            ResponseStatus.UNSUPPORTED,
            "recipe-only-pivot",
        ),
        (
            "pivot table of salary",
            ResponseStatus.CLARIFICATION_REQUIRED,
            "missing-pivot-row:",
        ),
    ],
)
def test_run_query_keeps_unsupported_and_clarification_structured(
    config: AppConfig,
    tmp_path: Path,
    *,
    query: str,
    status: ResponseStatus,
    marker: str,
) -> None:
    source = _workbook(tmp_path / "book.xlsx")
    before = _sha256(source)
    active = _config(config)
    output = resolve_output_path(source, active)
    recipe_path = resolve_pivot_recipe_path(output, active)

    response = run_query(query, source, config=active)

    assert response.status is status
    if status is ResponseStatus.UNSUPPORTED:
        assert response.unsupported is not None
        assert response.unsupported.operation == marker
        assert response.unsupported.required_phase == 4
    else:
        assert response.quick_replies or response.allow_free_text
        assert any(marker in warning for warning in response.warnings)
    assert not output.exists()
    assert not recipe_path.exists()
    assert _sha256(source) == before


def test_run_query_keeps_distinct_aggregates_on_one_field(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "book.xlsx")
    before = _sha256(source)
    active = _config(config)

    response = run_query(
        "sum salary and count salary by department", source, config=active
    )

    assert response.status is ResponseStatus.OK
    pivot = response.data["execution"]["pivot"]
    assert [item["function"] for item in pivot["recipe"]["value_fields"]] == [
        "sum",
        "count",
    ]
    output = resolve_output_path(source, active)
    written = load_workbook(output)
    try:
        helper = written[active.write.pivot_sheet_name]
        assert helper["B1"].value == "salary_sum"
        assert helper["C1"].value == "salary_count"
        assert helper["B2"].value == 170.0
        assert helper["C2"].value == 2
    finally:
        written.close()
    assert _sha256(source) == before


def test_run_query_accepts_negative_totals_instructions(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "book.xlsx")
    active = _config(config)

    response = run_query(
        "pivot sum salary by department without grand totals", source, config=active
    )

    assert response.status is ResponseStatus.OK
    pivot = response.data["execution"]["pivot"]
    assert pivot["recipe"]["totals"]["grand"] is False


def test_run_query_pivot_failure_leaves_no_partial_pair(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "book.xlsx")
    before = _sha256(source)
    active = _config(config, cap=1)
    output = resolve_output_path(source, active)
    recipe_path = resolve_pivot_recipe_path(output, active)

    response = run_query(
        "sum salary by department", source, config=active
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    assert any(
        item.startswith("pivot-cell-cap-exceeded:")
        for item in response.error.details["errors"]
    )
    assert response.data["execution"]["pivot"] is None
    assert not output.exists()
    assert not recipe_path.exists()
    assert _sha256(source) == before


def test_run_query_returns_structured_error_for_invalid_recipe_suffix(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "book.xlsx")
    before = _sha256(source)
    active = _config(config).model_copy(
        update={
            "write": config.write.model_copy(
                update={"pivot_recipe_suffix": "../evil.json"}
            )
        }
    )

    response = run_query("sum salary by department", source, config=active)

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    assert "safe single-filename" in response.error.message
    assert not resolve_output_path(source, active).exists()
    assert _sha256(source) == before

