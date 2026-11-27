"""Checkpoint 3B3: deterministic Phase 3 chart evaluation and contracts."""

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
from excel_assistant.schemas.workbook import ColumnType, SheetMeta, WorkbookSchema
from excel_assistant.workbook import load_workbook_schema, open_workbook_source
from tests.planning_helpers import config_with_phase

pytestmark = pytest.mark.unit

SHEET = "Employees"
DEPARTMENT = FieldRef(key="Employees!A", sheet=SHEET, header="department")
SALARY = FieldRef(key="Employees!B", sheet=SHEET, header="salary")
BONUS = FieldRef(key="Employees!C", sheet=SHEET, header="bonus")


def _write_chart_workbook(path: Path, rows: tuple[tuple[object, ...], ...]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["department", "salary", "bonus"])
    for row in rows:
        sheet.append(row)
    workbook.save(path)


def _reliable(schema: WorkbookSchema) -> WorkbookSchema:
    """Isolate cached-value evaluation from unrelated schema reliability gates."""

    return schema.model_copy(
        update={
            "is_reliable": True,
            "sheets": tuple(
                sheet.model_copy(update={"is_reliable": True})
                for sheet in schema.sheets
            ),
        }
    )


def _reliable_with_numeric_salary(schema: WorkbookSchema) -> WorkbookSchema:
    """Keep an uncached salary formula addressable as a numeric chart field."""

    sheets: list[SheetMeta] = []
    for sheet in _reliable(schema).sheets:
        columns = tuple(
            column.model_copy(update={"data_type": ColumnType.NUMERIC})
            if column.key == SALARY.key
            else column
            for column in sheet.columns
        )
        sheets.append(sheet.model_copy(update={"columns": columns}))
    return schema.model_copy(update={"sheets": tuple(sheets), "is_reliable": True})


@pytest.fixture
def chart_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "charts.xlsx"
    _write_chart_workbook(
        path,
        (
            ("IT", 100, 10),
            ("HR", 80, 20),
            ("IT", 60, 15),
            ("Ops", None, 5),
        ),
    )
    return path, load_workbook_schema(str(path))


def _validated(
    plan: OperationPlan,
    config: AppConfig,
    schema: WorkbookSchema,
) -> ValidatedPlan:
    return validate_plan(plan, config_with_phase(config, 3), schema)


def _chart_plan(
    *,
    chart_type: ChartType = ChartType.COLUMN,
    values: tuple[FieldRef, ...] = (SALARY, BONUS),
    title: str | None = "Pay by Team",
) -> OperationPlan:
    nodes = (
        ScanNode(id="scan1", sheet=SHEET),
        ChartNode(
            id="chart1",
            chart_type=chart_type,
            category_field=DEPARTMENT,
            value_fields=values,
            title=title,
            source_node="scan1",
        ),
    )
    return OperationPlan.from_nodes(
        nodes, query=f"{chart_type.value} chart of salary by department"
    )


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


@pytest.mark.parametrize(
    ("chart_type", "values", "expected_headers"),
    [
        (ChartType.PIE, (SALARY,), ("salary",)),
        (ChartType.DOUGHNUT, (SALARY,), ("salary",)),
        (ChartType.AREA, (SALARY, BONUS), ("salary", "bonus")),
    ],
)
def test_evaluator_supports_new_chart_types(
    config: AppConfig,
    chart_workbook: tuple[Path, WorkbookSchema],
    chart_type: ChartType,
    values: tuple[FieldRef, ...],
    expected_headers: tuple[str, ...],
) -> None:
    _, schema = chart_workbook
    plan = _validated(_chart_plan(chart_type=chart_type, values=values), config, schema)

    with open_workbook_source(chart_workbook[0]) as source:
        outcome = evaluate_plan(plan, source, schema, config)

    chart = outcome.chart
    assert chart is not None
    assert chart.chart_type is chart_type
    assert chart.node_id == "chart1"
    assert chart.source_sheet == SHEET
    assert chart.categories == ("IT", "HR", "IT", "Ops")
    assert chart.value_headers == expected_headers
    assert tuple(series.name for series in chart.series) == expected_headers
    assert chart.series[0].values == (100.0, 80.0, 60.0, None)
    if chart_type is ChartType.AREA:
        assert chart.series[1].values == (10.0, 20.0, 15.0, 5.0)
    else:
        assert len(chart.series) == 1
    assert chart.row_count == 4
    assert outcome.value.value == 4
    assert outcome.frame is None


@pytest.mark.parametrize(
    "chart_type", [ChartType.BAR, ChartType.COLUMN, ChartType.LINE]
)
def test_evaluator_preserves_existing_chart_types(
    config: AppConfig,
    chart_workbook: tuple[Path, WorkbookSchema],
    chart_type: ChartType,
) -> None:
    _, schema = chart_workbook
    plan = _validated(_chart_plan(chart_type=chart_type), config, schema)

    with open_workbook_source(chart_workbook[0]) as source:
        outcome = evaluate_plan(plan, source, schema, config)

    chart = outcome.chart
    assert chart is not None
    assert chart.chart_type is chart_type
    assert chart.value_headers == ("salary", "bonus")
    assert len(chart.series) == 2


def test_evaluator_rejects_cached_error_in_new_chart_category(
    config: AppConfig, tmp_path: Path
) -> None:
    path = tmp_path / "charts-category-error.xlsx"
    _write_chart_workbook(path, (("#DIV/0!", 100, 10), ("HR", 80, 20)))
    schema = load_workbook_schema(str(path))
    plan = _validated(
        _chart_plan(chart_type=ChartType.PIE, values=(SALARY,)),
        config,
        schema,
    )

    with open_workbook_source(path) as source, pytest.raises(ExecutionError) as exc:
        evaluate_plan(plan, source, schema, config)

    assert "Excel error" in exc.value.message
    assert exc.value.details["field"] == DEPARTMENT.key
    assert exc.value.details["error"] == "#DIV/0!"


def test_evaluator_rejects_cached_error_in_new_chart_value(
    config: AppConfig, tmp_path: Path
) -> None:
    path = tmp_path / "charts-value-error.xlsx"
    _write_chart_workbook(path, (("IT", "#DIV/0!", 10), ("HR", 80, 20)))
    schema = load_workbook_schema(str(path))
    plan = _validated(
        _chart_plan(chart_type=ChartType.AREA, values=(SALARY, BONUS)),
        config,
        schema,
    )

    with open_workbook_source(path) as source, pytest.raises(ExecutionError) as exc:
        evaluate_plan(plan, source, schema, config)

    assert "Excel error" in exc.value.message
    assert exc.value.details["field"] == SALARY.key
    assert exc.value.details["error"] == "#DIV/0!"


def test_evaluator_keeps_uncached_formula_blank_for_new_chart_type(
    config: AppConfig, tmp_path: Path
) -> None:
    path = tmp_path / "charts-uncached.xlsx"
    _write_chart_workbook(path, (("IT", 100, 10), ("HR", "=1/0", 20)))
    schema = _reliable_with_numeric_salary(load_workbook_schema(str(path)))
    plan = _validated(
        _chart_plan(chart_type=ChartType.DOUGHNUT, values=(SALARY,)),
        config,
        schema,
    )

    with open_workbook_source(path) as source:
        outcome = evaluate_plan(plan, source, schema, config)

    chart = outcome.chart
    assert chart is not None
    assert chart.series[0].values == (100.0, None)


def test_executor_reports_cached_chart_error_without_writing(
    config: AppConfig, tmp_path: Path
) -> None:
    path = tmp_path / "charts-executor-error.xlsx"
    _write_chart_workbook(path, (("IT", "#DIV/0!", 10), ("HR", 80, 20)))
    schema = load_workbook_schema(str(path))
    plan = _validated(
        _chart_plan(chart_type=ChartType.AREA, values=(SALARY, BONUS)),
        config,
        schema,
    )
    before = hashlib.sha256(path.read_bytes()).hexdigest()

    result = execute_validated_plan_from_path(
        plan, path, schema, config_with_phase(config, 3)
    )

    assert result.status is ExecutionStatus.FAILED
    assert any("Excel error" in error for error in result.errors)
    assert not any("writer does not yet support" in error for error in result.errors)
    assert result.output_path is None
    assert hashlib.sha256(path.read_bytes()).hexdigest() == before


@pytest.mark.parametrize(
    ("chart_type", "values"),
    [
        (ChartType.PIE, (SALARY,)),
        (ChartType.DOUGHNUT, (SALARY,)),
        (ChartType.AREA, (SALARY, BONUS)),
    ],
)
def test_executor_writes_new_chart_types_after_3b4_writer_support(
    config: AppConfig,
    chart_workbook: tuple[Path, WorkbookSchema],
    chart_type: ChartType,
    values: tuple[FieldRef, ...],
) -> None:
    path, schema = chart_workbook
    plan = _validated(_chart_plan(chart_type=chart_type, values=values), config, schema)
    before = hashlib.sha256(path.read_bytes()).hexdigest()

    result = execute_validated_plan_from_path(
        plan, path, schema, config_with_phase(config, 3)
    )

    assert result.status is ExecutionStatus.OK
    assert result.errors == ()
    assert result.output_path is not None
    assert result.chart is not None
    assert result.chart.chart_type is chart_type
    assert result.chart.sheet_name == config.write.chart_sheet_name
    assert hashlib.sha256(path.read_bytes()).hexdigest() == before

    written = load_workbook(result.output_path)
    try:
        helper = written[config.write.chart_sheet_name]
        assert len(helper._charts) == 1  # noqa: SLF001 - openpyxl chart container
    finally:
        written.close()
