"""Checkpoint 4C: validated-plan execution of static pivot summaries."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant.config import AppConfig, PhaseConfig
from excel_assistant.execution.executor import (
    execute_validated_plan_detailed,
)
from excel_assistant.execution.writer import (
    resolve_output_path,
    resolve_pivot_recipe_path,
)
from excel_assistant.planning import OperationPlanner
from excel_assistant.schemas.execution import ExecutionStatus
from excel_assistant.schemas.planning import PlanStatus, validated_plan_from_outcome
from excel_assistant.workbook import load_workbook_schema, open_workbook_source
from tests.planning_helpers import make_decision, make_pivot_result

pytestmark = pytest.mark.unit

SHEET = "Employees"


def _config(config: AppConfig, *, cap: int | None = None) -> AppConfig:
    phase = PhaseConfig(current_phase=4)
    if cap is not None:
        phase = phase.model_copy(update={"pivot_cell_cap": cap})
    return config.model_copy(update={"phase": phase})


def _workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["department", "salary"])
    for row in (("Sales", 100), ("HR", 80), ("Sales", 70)):
        sheet.append(list(row))
    workbook.save(path)
    return path.resolve()


def _validated(config: AppConfig, path: Path):
    schema = load_workbook_schema(str(path))
    outcome = OperationPlanner(config).plan(
        make_decision(make_pivot_result()), schema
    )
    assert outcome.status is PlanStatus.PLANNED
    return validated_plan_from_outcome(outcome), schema


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_executor_publishes_pivot_artifact_and_writes_pair(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "book.xlsx")
    before = _sha256(source)
    active = _config(config)
    validated, schema = _validated(active, source)

    with open_workbook_source(source) as opened:
        bundle = execute_validated_plan_detailed(
            validated, opened, schema, active
        )

    result = bundle.result
    assert result.status is ExecutionStatus.OK
    assert result.formula is None
    assert result.formula_written is False
    assert bundle.validation is None
    assert result.message.startswith("Static summary table written")
    assert result.pivot is not None

    output = Path(result.output_path or "")
    recipe_path = resolve_pivot_recipe_path(output, active)
    assert result.pivot.recipe_path == str(recipe_path)
    assert result.pivot.recipe.source_hash == before
    assert result.pivot.recipe.plan_hash == validated.plan_hash
    assert len(result.pivot.recipe.data_hash) == 64
    assert len(result.pivot.recipe_hash) == 64
    assert len(result.pivot.artifact_hash) == 64
    assert result.pivot.row_count == 2
    assert result.pivot.column_count == 2
    assert result.pivot.cell_count == 4
    assert result.pivot.recipe.cell_count == 4

    written = load_workbook(output)
    try:
        helper = written[active.write.pivot_sheet_name]
        assert [helper.cell(row=1, column=index).value for index in (1, 2)] == [
            "department",
            "salary_sum",
        ]
        assert [helper.cell(row=row, column=1).value for row in (2, 3)] == [
            "Sales",
            "HR",
        ]
        assert helper["B2"].value == 170.0
        assert helper["B3"].value == 80.0
        assert helper["B4"].value is None
    finally:
        written.close()

    payload = json.loads(recipe_path.read_text(encoding="utf-8"))
    assert payload["artifact_hash"] == result.pivot.artifact_hash
    assert payload["recipe_hash"] == result.pivot.recipe_hash
    assert _sha256(source) == before


def test_executor_cap_failure_returns_typed_failure_before_writing(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _workbook(tmp_path / "book.xlsx")
    before = _sha256(source)
    active = _config(config, cap=1)
    validated, schema = _validated(active, source)
    output = resolve_output_path(source, active)
    recipe_path = resolve_pivot_recipe_path(output, active)

    with open_workbook_source(source) as opened:
        result = execute_validated_plan_detailed(
            validated, opened, schema, active
        ).result

    assert result.status is ExecutionStatus.FAILED
    assert result.pivot is None
    assert result.output_path is None
    assert any(
        item.startswith("pivot-cell-cap-exceeded:") for item in result.errors
    )
    assert not output.exists()
    assert not recipe_path.exists()
    assert _sha256(source) == before
