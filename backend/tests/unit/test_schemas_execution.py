"""Execution, provenance and preflight contract tests."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from excel_assistant.enums import (
    EngineTag,
    FormulaCompatibility,
    RecalcState,
    WritePolicy,
)
from excel_assistant.schemas.execution import (
    AuditEntry,
    ChartData,
    ChartSeries,
    ExecutionResult,
    ExecutionStatus,
    FidelityFinding,
    FidelityReport,
    FidelityRisk,
    FormulaSpec,
    IndependentValue,
    SourceFormulaCell,
    SourceIntegrityReport,
    TableResult,
)
from excel_assistant.schemas.plan import ChartType

pytestmark = pytest.mark.unit


def test_formula_spec_requires_excel_prefix() -> None:
    with pytest.raises(ValidationError):
        FormulaSpec(formula="SUM(A1:A2)", target_sheet="Results")

    spec = FormulaSpec(
        formula="=SUM(A1:A2)",
        target_sheet="Assistant Results",
        target_cell="H2",
        explanation="Sum of A1:A2",
        functions_used=("SUM",),
    )
    assert spec.formula.startswith("=")


def test_formula_spec_array_entry_flag_defaults_to_false() -> None:
    spec = FormulaSpec(formula="=SUM(A1:A2)", target_sheet="Results")
    assert spec.requires_legacy_array_entry is False

    flagged = FormulaSpec(
        formula="=SUM(A1:A2)",
        target_sheet="Results",
        compatibility=FormulaCompatibility.LEGACY,
        requires_legacy_array_entry=True,
    )
    assert flagged.requires_legacy_array_entry is True


def test_formula_target_cell_validation() -> None:
    with pytest.raises(ValidationError):
        FormulaSpec(
            formula="=SUM(A1:A2)",
            target_sheet="Results",
            target_cell="Results!A1",
        )
    with pytest.raises(ValidationError):
        FormulaSpec(
            formula="=SUM(A1:A2)",
            target_sheet="Results",
            target_cell="Total1",
        )

    absolute = FormulaSpec(
        formula="=SUM($A$1:$A$2)",
        target_sheet="Results",
        target_cell="$H$2",
    )
    assert absolute.target_cell == "$H$2"


def test_fidelity_report_detects_risks() -> None:
    report = FidelityReport(
        path="hr.xlsx",
        findings=(
            FidelityFinding(
                risk=FidelityRisk.CHARTS,
                parts=("xl/charts/chart1.xml",),
                impact="Charts may not survive a save",
            ),
        ),
    )
    assert report.has_risks is True
    assert FidelityReport(path="clean.xlsx").has_risks is False


def test_source_integrity_report() -> None:
    report = SourceIntegrityReport(
        path="hr.xlsx",
        uncached_formula_cells=(
            SourceFormulaCell(sheet="Employees", cell="D2", formula="=B2*C2"),
        ),
        cached_formula_cells=4,
    )
    assert report.has_uncached is True

    clean = SourceIntegrityReport(path="hr.xlsx", cached_formula_cells=4)
    assert clean.has_uncached is False


def test_execution_result_rules() -> None:
    value_only = ExecutionResult(status=ExecutionStatus.OK, message="computed")
    assert value_only.recalc_state is None

    formula = FormulaSpec(formula="=SUM(A1:A2)", target_sheet="Results")
    preview = ExecutionResult(
        status=ExecutionStatus.OK,
        message="formula generated; awaiting write confirmation",
        formula=formula,
    )
    assert preview.output_path is None
    assert preview.recalc_state is RecalcState.PENDING

    with pytest.raises(ValidationError):
        ExecutionResult(status=ExecutionStatus.FAILED, message="boom")

    failed = ExecutionResult(
        status=ExecutionStatus.FAILED,
        message="boom",
        errors=("formula invalid",),
    )
    assert failed.errors == ("formula invalid",)


def test_table_result_is_json_safe_and_counts_rows() -> None:
    table = TableResult(
        columns=("name", "score"),
        rows=(("Ada", 9.5), ("Grace", None)),
    )
    assert table.row_count == 2
    dumped = table.model_dump(mode="json")
    assert dumped["rows"] == [["Ada", 9.5], ["Grace", None]]
    assert dumped["row_count"] == 2


def test_independent_value_is_tagged_as_pandas() -> None:
    value = IndependentValue(value=42.5)
    assert value.engine is EngineTag.PANDAS_INDEPENDENT

    nan = IndependentValue(is_nan=True)
    assert nan.value is None

    error = IndependentValue(error="#DIV/0!")
    assert error.engine is EngineTag.PANDAS_INDEPENDENT

    with pytest.raises(ValidationError):
        IndependentValue(value=1.0, is_nan=True)
    with pytest.raises(ValidationError):
        IndependentValue(value=1.0, error="#DIV/0!")
    with pytest.raises(ValidationError):
        IndependentValue(is_nan=True, error="#DIV/0!")


def test_audit_entry_defaults() -> None:
    entry = AuditEntry(
        plan_id="plan-1",
        ast_hash="deadbeef",
        source_path="hr.xlsx",
        write_policy=WritePolicy.COPY_ONLY,
    )
    assert len(entry.run_id) == 32
    assert entry.timestamp.tzinfo is not None


def _chart_data(
    chart_type: ChartType,
    *,
    series_count: int = 1,
) -> ChartData:
    headers = tuple(f"value{index}" for index in range(series_count))
    return ChartData(
        node_id="chart1",
        chart_type=chart_type,
        title="Team pay",
        source_sheet="Employees",
        category_header="department",
        categories=("IT", "HR"),
        value_headers=headers,
        series=tuple(
            ChartSeries(name=header, values=(1.0, 2.0)) for header in headers
        ),
    )


@pytest.mark.parametrize(
    "chart_type",
    [
        ChartType.BAR,
        ChartType.COLUMN,
        ChartType.LINE,
        ChartType.PIE,
        ChartType.DOUGHNUT,
        ChartType.AREA,
    ],
)
def test_chart_data_accepts_phase_three_chart_types(chart_type: ChartType) -> None:
    chart = _chart_data(chart_type)

    assert chart.chart_type is chart_type
    assert chart.row_count == 2
    assert chart.model_dump(mode="json")["chart_type"] == chart_type.value


@pytest.mark.parametrize("chart_type", [ChartType.PIE, ChartType.DOUGHNUT])
def test_chart_data_rejects_multi_value_single_series_types(
    chart_type: ChartType,
) -> None:
    with pytest.raises(ValidationError, match="exactly one value field"):
        _chart_data(chart_type, series_count=2)


def test_chart_data_accepts_multi_series_area() -> None:
    chart = _chart_data(ChartType.AREA, series_count=2)

    assert chart.value_headers == ("value0", "value1")
    assert len(chart.series) == 2


def test_chart_data_rejects_scatter_even_with_valid_shape() -> None:
    with pytest.raises(ValidationError, match="Phase 3 supports only"):
        _chart_data(ChartType.SCATTER)
