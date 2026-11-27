"""Checkpoint 3B5: public-facade end-to-end Phase 3 chart verification.

The writer and COM layers are covered separately. This module proves that the
public ``run_query`` facade joins NLU, planning, validation, evaluation,
execution and writing for every supported chart type, and that failures and
workbook-safety guarantees reach the same API envelope.
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart
from openpyxl.packaging.custom import StringProperty

from excel_assistant.config import AppConfig, OrchestrationConfig, PhaseConfig
from excel_assistant.confidence import orchestrate_query
from excel_assistant.enums import Decision
from excel_assistant.execution.writer import (
    _CHART_HELPER_MARKER,
    _CHART_HELPER_MARKER_CELL,
    _CHART_HELPER_PROPERTY,
    _chart_helper_provenance,
    resolve_output_path,
)
from excel_assistant.pipeline import run_query
from excel_assistant.planning import plan_operation
from excel_assistant.schemas.api import ResponseStatus
from excel_assistant.schemas.nlu import ChartKind
from excel_assistant.schemas.plan import ChartNode, ChartType, NodeKind
from excel_assistant.schemas.planning import PlanStatus
from excel_assistant.workbook import load_workbook_schema

pytestmark = pytest.mark.integration

SHEET = "Employees"
HEADERS = ("department", "salary", "bonus")
ROWS = (
    ("IT", 100, 10),
    ("HR", 80, 20),
    ("Ops", 60, 30),
)

CHART_CASES = (
    pytest.param(
        "bar chart of salary by department",
        ChartKind.BAR,
        ChartType.BAR,
        BarChart,
        ("salary",),
        "bar",
        id="bar",
    ),
    pytest.param(
        "column chart of salary by department",
        ChartKind.COLUMN,
        ChartType.COLUMN,
        BarChart,
        ("salary",),
        "col",
        id="column",
    ),
    pytest.param(
        "line chart of salary by department",
        ChartKind.LINE,
        ChartType.LINE,
        LineChart,
        ("salary",),
        None,
        id="line",
    ),
    pytest.param(
        "pie chart of salary by department",
        ChartKind.PIE,
        ChartType.PIE,
        PieChart,
        ("salary",),
        None,
        id="pie",
    ),
    pytest.param(
        "doughnut chart of salary by department",
        ChartKind.DOUGHNUT,
        ChartType.DOUGHNUT,
        DoughnutChart,
        ("salary",),
        None,
        id="doughnut",
    ),
    pytest.param(
        "area chart of salary and bonus by department",
        ChartKind.AREA,
        ChartType.AREA,
        AreaChart,
        ("salary", "bonus"),
        None,
        id="area",
    ),
)


def _config(config: AppConfig, *, phase: int = 3) -> AppConfig:
    return config.model_copy(
        update={
            "phase": PhaseConfig(current_phase=phase),
            "orchestration": OrchestrationConfig(semantic_enabled=False),
        }
    )


def _write_workbook(
    path: Path,
    *,
    headers: tuple[str, ...] = HEADERS,
    rows: tuple[tuple[object, ...], ...] = ROWS,
) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(list(headers))
    for row in rows:
        sheet.append(list(row))
    workbook.save(path)
    return path


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _category_reference(series: Any) -> str | None:
    categories = series.cat
    if categories is None:
        return None
    for name in ("numRef", "strRef", "multiLvlStrRef"):
        reference = getattr(categories, name, None)
        if reference is not None and getattr(reference, "f", None):
            return str(reference.f)
    return None


def _sheet_provenance(workbook: Any) -> str | None:
    for item in workbook.custom_doc_props.props:
        if item.name == _CHART_HELPER_PROPERTY:
            return str(item.value)
    return None


@pytest.mark.parametrize(
    (
        "query",
        "expected_kind",
        "expected_type",
        "expected_class",
        "expected_values",
        "expected_bar_type",
    ),
    CHART_CASES,
)
def test_supported_chart_evidence_plans_and_validates_as_scan_chart(
    config: AppConfig,
    tmp_path: Path,
    query: str,
    expected_kind: ChartKind,
    expected_type: ChartType,
    expected_class: type,
    expected_values: tuple[str, ...],
    expected_bar_type: str | None,
) -> None:
    del expected_class, expected_bar_type
    source = _write_workbook(tmp_path / "planning.xlsx")
    active = _config(config)
    schema = load_workbook_schema(str(source))

    decision = orchestrate_query(query, config=active)
    assert decision.decision is Decision.PROCEED
    assert decision.result.chart is not None
    assert decision.result.chart.chart_type is expected_kind

    outcome = plan_operation(decision, schema, active)
    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (NodeKind.SCAN, NodeKind.CHART)

    chart = outcome.plan.nodes[-1]
    assert isinstance(chart, ChartNode)
    assert chart.chart_type is expected_type
    assert chart.source_node == "scan1"
    assert chart.category_field is not None
    assert chart.category_field.header == "department"
    assert [field.header for field in chart.value_fields] == list(expected_values)


@pytest.mark.parametrize(
    (
        "query",
        "expected_kind",
        "expected_type",
        "expected_class",
        "expected_values",
        "expected_bar_type",
    ),
    CHART_CASES,
)
def test_supported_chart_types_execute_end_to_end(
    config: AppConfig,
    tmp_path: Path,
    query: str,
    expected_kind: ChartKind,
    expected_type: ChartType,
    expected_class: type,
    expected_values: tuple[str, ...],
    expected_bar_type: str | None,
) -> None:
    del expected_kind
    source = _write_workbook(tmp_path / "payroll.xlsx")
    before = _sha256(source)
    active = _config(config)

    response = run_query(
        query, source, config=active, session_id=f"3b5-{expected_type.value}"
    )

    assert response.status is ResponseStatus.OK, response.model_dump(mode="json")
    assert response.error is None
    json.dumps(response.model_dump(mode="json"))
    assert response.data["plan_id"].startswith("plan-")
    assert len(response.data["plan_hash"]) == 64

    execution = response.data["execution"]
    assert execution["status"] == "ok"
    assert response.data["validation"] is None
    assert execution["errors"] == []
    assert execution["chart"] is not None
    assert execution["output_path"]

    artifact = execution["chart"]
    assert set(artifact) == {
        "chart_type",
        "title",
        "source_sheet",
        "sheet_name",
        "anchor_cell",
        "category_header",
        "value_headers",
        "series_count",
        "row_count",
    }
    assert artifact["chart_type"] == expected_type.value
    assert artifact["source_sheet"] == SHEET
    assert artifact["sheet_name"] == active.write.chart_sheet_name
    assert artifact["anchor_cell"] == active.write.chart_anchor_cell
    assert artifact["category_header"] == "department"
    assert artifact["value_headers"] == list(expected_values)
    assert artifact["series_count"] == len(expected_values)
    assert artifact["row_count"] == len(ROWS)
    assert _sha256(source) == before

    written = load_workbook(execution["output_path"])
    try:
        helper = written[artifact["sheet_name"]]
        assert [helper.cell(row=1, column=1).value] == ["department"]
        assert [
            helper.cell(row=1, column=index).value
            for index in range(2, len(expected_values) + 2)
        ] == list(expected_values)
        assert [helper.cell(row=row, column=1).value for row in range(2, 5)] == [
            "IT",
            "HR",
            "Ops",
        ]
        for column_index, header in enumerate(expected_values, start=2):
            source_index = column_index - 1
            assert [
                helper.cell(row=row, column=column_index).value for row in range(2, 5)
            ] == [row[source_index] for row in ROWS]
            assert header == helper.cell(row=1, column=column_index).value

        assert len(helper._charts) == 1  # noqa: SLF001 - openpyxl chart container
        chart_object = helper._charts[0]  # noqa: SLF001
        assert isinstance(chart_object, expected_class)
        if expected_bar_type is not None:
            assert chart_object.type == expected_bar_type
        assert len(chart_object.series) == len(expected_values)

        for index, series in enumerate(chart_object.series):
            value_column = chr(ord("B") + index)
            category = _category_reference(series)
            assert category is not None
            assert f"'{artifact['sheet_name']}'!$A$2:$A$4" in category
            assert series.val is not None and series.val.numRef is not None
            assert (
                f"'{artifact['sheet_name']}'!${value_column}$2:${value_column}$4"
                in series.val.numRef.f
            )
            assert series.tx is not None and series.tx.strRef is not None
            assert series.tx.strRef.f.endswith(f"{value_column}1")

        assert chart_object.anchor._from.col == 4  # noqa: SLF001 - E column
        assert chart_object.anchor._from.row == 1  # noqa: SLF001 - row 2
        assert helper[_CHART_HELPER_MARKER_CELL].value == _CHART_HELPER_MARKER
        assert _sheet_provenance(written) == _chart_helper_provenance(
            artifact["sheet_name"]
        )
    finally:
        written.close()


@pytest.mark.parametrize(
    ("query", "rows", "expected_field"),
    [
        (
            "pie chart of salary by department",
            (("#DIV/0!", 100, 10), ("HR", 80, 20)),
            "Employees!A",
        ),
        (
            "area chart of salary and bonus by department",
            (("IT", "#DIV/0!", 10), ("HR", 80, 20)),
            "Employees!B",
        ),
    ],
    ids=["category", "value"],
)
def test_cached_chart_errors_fail_end_to_end_without_mutation(
    config: AppConfig,
    tmp_path: Path,
    query: str,
    rows: tuple[tuple[object, ...], ...],
    expected_field: str,
) -> None:
    source = _write_workbook(tmp_path / "cached-error.xlsx", rows=rows)
    before = _sha256(source)
    active = _config(config)

    response = run_query(query, source, config=active)

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    assert expected_field in response.error.message
    assert response.error.details["plan_id"] == response.data["plan_id"]

    execution = response.data["execution"]
    assert execution["status"] == "failed"
    assert execution["chart"] is None
    assert execution["output_path"] is None
    assert execution["errors"]
    assert execution["errors"][0].startswith("execution_error:")
    assert response.error.details["errors"] == execution["errors"]

    assert not resolve_output_path(source, active).exists()
    assert _sha256(source) == before
    written = load_workbook(source)
    try:
        assert active.write.chart_sheet_name not in written.sheetnames
        assert written[SHEET]["A2"].value == rows[0][0]
    finally:
        written.close()


def test_uncached_formula_warning_reaches_final_api_response(
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source = _write_workbook(
        tmp_path / "uncached.xlsx",
        headers=("department", "salary", "bonus", "note"),
        rows=(
            ("IT", 100, 10, "=1/0"),
            ("HR", 80, 20, "ok"),
            ("Ops", 60, 30, "ok"),
        ),
    )
    active = _config(config)

    response = run_query(
        "column chart of salary by department", source, config=active
    )

    assert response.status is ResponseStatus.OK, response.model_dump(mode="json")
    expected_warning = (
        "source-integrity:1 uncached formula cells; values are unknown, never zero"
    )
    assert expected_warning in response.warnings
    assert not any(
        "values are zero" in warning or "as zero" in warning
        for warning in response.warnings
    )

    integrity = response.data["source_integrity"]
    assert integrity["has_uncached"] is True
    assert len(integrity["uncached_formula_cells"]) == 1
    assert integrity["uncached_formula_cells"][0]["sheet"] == SHEET
    assert integrity["uncached_formula_cells"][0]["cell"] == "D2"
    assert integrity["uncached_formula_cells"][0]["formula"] == "=1/0"

    execution = response.data["execution"]
    assert execution["status"] == "ok"
    assert execution["chart"]["value_headers"] == ["salary"]
    written = load_workbook(execution["output_path"])
    try:
        helper = written[active.write.chart_sheet_name]
        assert [helper.cell(row=row, column=2).value for row in (2, 3, 4)] == [
            100,
            80,
            60,
        ]
    finally:
        written.close()


def test_chart_helper_collision_is_rejected_without_deleting_user_sheet(
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source = _write_workbook(
        tmp_path / "collision.xlsx",
        headers=("team", "pay"),
        rows=(("A", 5), ("B", 6)),
    )
    active = _config(config)
    workbook = load_workbook(source)
    try:
        user_sheet = workbook.create_sheet(active.write.chart_sheet_name)
        user_sheet.append(["department", "salary"])
        user_sheet.append(["KEEP", 999])
        workbook.save(source)
    finally:
        workbook.close()
    before = _sha256(source)

    response = run_query(
        "column chart of salary by department", source, config=active
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed", response.model_dump(mode="json")
    execution = response.data["execution"]
    assert execution["status"] == "failed"
    assert execution["chart"] is None
    assert execution["output_path"] is None
    assert not resolve_output_path(source, active).exists()
    assert _sha256(source) == before

    written = load_workbook(source)
    try:
        user_sheet = written[active.write.chart_sheet_name]
        assert user_sheet["A1"].value == "department"
        assert user_sheet["A2"].value == "KEEP"
        assert user_sheet["B2"].value == 999
        assert user_sheet[_CHART_HELPER_MARKER_CELL].value is None
        assert _sheet_provenance(written) is None
    finally:
        written.close()


def test_generated_helper_is_replaced_by_provenance_through_pipeline(
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source = _write_workbook(
        tmp_path / "proven-helper.xlsx",
        headers=("team", "pay"),
        rows=(("A", 5), ("B", 6)),
    )
    active = _config(config)
    workbook = load_workbook(source)
    try:
        helper = workbook.create_sheet(active.write.chart_sheet_name)
        helper.append(["department", "salary"])
        helper.append(["OLD", 999])
        helper[_CHART_HELPER_MARKER_CELL] = _CHART_HELPER_MARKER
        workbook.custom_doc_props.append(
            StringProperty(
                name=_CHART_HELPER_PROPERTY,
                value=_chart_helper_provenance(active.write.chart_sheet_name),
            )
        )
        workbook.save(source)
    finally:
        workbook.close()
    before = _sha256(source)

    response = run_query(
        "column chart of salary by department", source, config=active
    )

    assert response.status is ResponseStatus.OK, response.model_dump(mode="json")
    assert "chart-sheet-replaced" in response.warnings
    execution = response.data["execution"]
    assert execution["status"] == "ok"
    assert execution["chart"]["sheet_name"] == active.write.chart_sheet_name
    assert execution["chart"]["source_sheet"] == active.write.chart_sheet_name
    assert _sha256(source) == before

    written = load_workbook(execution["output_path"])
    try:
        helper = written[active.write.chart_sheet_name]
        assert len(helper._charts) == 1  # noqa: SLF001 - openpyxl chart container
        assert helper[_CHART_HELPER_MARKER_CELL].value == _CHART_HELPER_MARKER
        assert _sheet_provenance(written) == _chart_helper_provenance(
            active.write.chart_sheet_name
        )
        assert written["Employees"]["A1"].value == "team"
    finally:
        written.close()


@pytest.mark.parametrize(
    "query",
    [
        "scatter chart of salary by department",
        "bubble chart of salary by department",
    ],
    ids=["scatter", "bubble"],
)
def test_unsupported_chart_evidence_is_clarified_without_substitution(
    config: AppConfig,
    tmp_path: Path,
    query: str,
) -> None:
    source = _write_workbook(tmp_path / "unsupported.xlsx")
    before = _sha256(source)
    active = _config(config)

    response = run_query(query, source, config=active)

    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert response.error is None
    unsupported_warnings = [
        warning
        for warning in response.warnings
        if warning.startswith("unsupported-chart-type:")
    ]
    assert len(unsupported_warnings) == 1
    assert "scatter and bubble charts are not supported" in unsupported_warnings[0]
    assert (
        "only bar, column, line, pie, doughnut and area charts are supported"
        in unsupported_warnings[0]
    )
    assert "No chart was created or substituted" in unsupported_warnings[0]
    assert response.data.get("execution") is None
    assert not resolve_output_path(source, active).exists()
    assert _sha256(source) == before
