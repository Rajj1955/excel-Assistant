"""Checkpoint 3: deterministic cached-value evaluation for Phase 3A charts."""

from __future__ import annotations

from pathlib import Path

import hashlib

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant.config import AppConfig
from excel_assistant.errors import ExecutionError
from excel_assistant.execution import execute_validated_plan_from_path
from excel_assistant.execution.evaluator import (
    _chart_category_value,
    _chart_numeric_values,
    evaluate_plan,
)
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.plan import ChartNode, ChartType, FieldRef, OperationPlan, ScanNode
from excel_assistant.schemas.execution import ExecutionStatus
from excel_assistant.schemas.planning import ValidatedPlan
from excel_assistant.schemas.workbook import WorkbookSchema
from excel_assistant.workbook import load_workbook_schema, open_workbook_source
from tests.planning_helpers import config_with_phase

pytestmark = pytest.mark.unit

SHEET = "Employees"
DEPARTMENT = FieldRef(key="Employees!A", sheet=SHEET, header="department")
SALARY = FieldRef(key="Employees!B", sheet=SHEET, header="salary")
BONUS = FieldRef(key="Employees!C", sheet=SHEET, header="bonus")


@pytest.fixture
def chart_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "charts.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["department", "salary", "bonus"])
    for row in (
        ("IT", 100, 10),
        ("HR", 80, 20),
        ("IT", 60, 15),
        ("Ops", None, 5),
    ):
        sheet.append(row)
    workbook.save(path)
    return path, load_workbook_schema(str(path))


def _validated(
    plan: OperationPlan,
    config: AppConfig,
    schema: WorkbookSchema,
) -> ValidatedPlan:
    return validate_plan(plan, config_with_phase(config, 3), schema)


def _chart_plan(
    *,
    values: tuple[FieldRef, ...] = (SALARY, BONUS),
    title: str | None = "Pay by Team",
) -> OperationPlan:
    nodes = (
        ScanNode(id="scan1", sheet=SHEET),
        ChartNode(
            id="chart1",
            chart_type=ChartType.COLUMN,
            category_field=DEPARTMENT,
            value_fields=values,
            title=title,
            source_node="scan1",
        ),
    )
    return OperationPlan.from_nodes(nodes, query="column chart of salary by department")


def test_chart_evaluation_uses_cached_values_in_scan_order(
    config: AppConfig,
    chart_workbook: tuple[Path, WorkbookSchema],
) -> None:
    path, schema = chart_workbook
    plan = _validated(_chart_plan(), config, schema)

    with open_workbook_source(path) as source:
        first = evaluate_plan(plan, source, schema, config)
        second = evaluate_plan(plan, source, schema, config)

    chart = first.chart
    assert chart is not None
    assert chart.node_id == "chart1"
    assert chart.chart_type is ChartType.COLUMN
    assert chart.title == "Pay by Team"
    assert chart.source_sheet == SHEET
    assert chart.category_header == "department"
    assert chart.categories == ("IT", "HR", "IT", "Ops")
    assert chart.value_headers == ("salary", "bonus")
    assert [series.name for series in chart.series] == ["salary", "bonus"]
    assert chart.series[0].values == (100.0, 80.0, 60.0, None)
    assert chart.series[1].values == (10.0, 20.0, 15.0, 5.0)
    assert chart.row_count == 4
    assert first.value.value == 4
    assert first.frame is None
    assert first.warnings == ()
    assert second.chart == chart


def test_chart_evaluation_accepts_one_value_field(
    config: AppConfig,
    chart_workbook: tuple[Path, WorkbookSchema],
) -> None:
    _, schema = chart_workbook
    plan = _validated(_chart_plan(values=(SALARY,), title=None), config, schema)

    with open_workbook_source(chart_workbook[0]) as source:
        outcome = evaluate_plan(plan, source, schema, config)

    chart = outcome.chart
    assert chart is not None
    assert chart.value_headers == ("salary",)
    assert len(chart.series) == 1
    assert chart.title is None


def test_chart_helpers_never_invent_values() -> None:
    assert _chart_category_value(None, field_key="department") is None
    assert _chart_category_value(7, field_key="department") == 7

    values = _chart_numeric_values(
        pd.Series([1, None, 2.5]), field_key="salary"
    )
    assert values == (1.0, None, 2.5)
    with pytest.raises(ExecutionError) as exc:
        _chart_numeric_values(pd.Series([1, "#DIV/0!"]), field_key="salary")
    assert "Excel error" in exc.value.message

    with pytest.raises(ExecutionError):
        _chart_numeric_values(pd.Series(["n/a"]), field_key="salary")

    with pytest.raises(ExecutionError):
        _chart_category_value("#N/A", field_key="department")


def test_executor_writes_chart_and_reports_metadata(
    config: AppConfig,
    chart_workbook: tuple[Path, WorkbookSchema],
) -> None:
    path, schema = chart_workbook
    before = hashlib.sha256(path.read_bytes()).hexdigest()
    active = config_with_phase(config, 3)
    plan = _validated(_chart_plan(), config, schema)

    result = execute_validated_plan_from_path(plan, path, schema, active)

    assert result.status is ExecutionStatus.OK
    assert result.formula is None
    assert result.chart is not None
    assert result.chart.chart_type is ChartType.COLUMN
    assert result.chart.title == "Pay by Team"
    assert result.chart.sheet_name == active.write.chart_sheet_name
    assert result.chart.anchor_cell == active.write.chart_anchor_cell
    assert result.chart.row_count == 4
    assert result.chart.series_count == 2
    assert result.chart.category_header == "department"
    assert result.chart.value_headers == ("salary", "bonus")
    assert hashlib.sha256(path.read_bytes()).hexdigest() == before

    written = load_workbook(result.output_path)
    try:
        helper = written[active.write.chart_sheet_name]
        assert helper["A2"].value == "IT"
        assert helper["B2"].value == 100
        assert len(helper._charts) == 1  # noqa: SLF001
    finally:
        written.close()
