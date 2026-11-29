"""Execution, provenance and preflight contract tests."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from excel_assistant.enums import (
    EngineTag,
    FormulaCompatibility,
    OutputMode,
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
    PivotArtifact,
    PivotData,
    PivotRecipe,
    SourceFormulaCell,
    SourceIntegrityReport,
    TableResult,
)
from excel_assistant.schemas.nlu import AggregateFunction
from excel_assistant.schemas.plan import (
    ChartType,
    FieldRef,
    PivotTotals,
    PivotValue,
)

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


def _pivot_data() -> PivotData:
    return PivotData(
        node_id="pivot1",
        source_sheet="Employees",
        row_fields=(
            FieldRef(
                key="Employees!C",
                sheet="Employees",
                header="department",
            ),
        ),
        value_fields=(
            PivotValue(
                field=FieldRef(
                    key="Employees!A",
                    sheet="Employees",
                    header="salary",
                ),
                function=AggregateFunction.SUM,
                alias="total_salary",
            ),
        ),
        totals=PivotTotals(rows=True, columns=False, grand=True),
        headers=("department", "total_salary"),
        cells=(("IT", 90), ("HR", 80)),
    )


def _pivot_recipe(data: PivotData) -> PivotRecipe:
    return PivotRecipe(
        source_sheet=data.source_sheet,
        source_hash="a" * 64,
        plan_hash="b" * 64,
        data_hash=data.content_hash,
        row_fields=data.row_fields,
        column_fields=data.column_fields,
        value_fields=data.value_fields,
        totals=data.totals,
        output_mode=data.output_mode,
        cell_count=data.cell_count,
    )


def test_pivot_data_is_json_safe_and_content_hash_is_deterministic() -> None:
    data = _pivot_data()
    dumped = data.model_dump(mode="json")

    assert data.row_count == 2
    assert data.column_count == 2
    assert data.cell_count == 4
    assert dumped["cells"] == [["IT", 90], ["HR", 80]]
    assert dumped["content_hash"] == data.content_hash
    assert data.content_hash == _pivot_data().content_hash

    invalid = dict(dumped)
    invalid["output_mode"] = OutputMode.RECIPE_ONLY.value
    with pytest.raises(ValidationError, match="summary_table"):
        PivotData.model_validate(invalid)

    ragged = dict(dumped)
    ragged["cells"] = [["IT", 90], ["HR"]]
    with pytest.raises(ValidationError, match="match the header count"):
        PivotData.model_validate(ragged)


def test_pivot_recipe_hash_is_deterministic_and_provenance_sensitive() -> None:
    data = _pivot_data()
    recipe = _pivot_recipe(data)

    assert recipe.recipe_version == 1
    assert recipe.data_hash == data.content_hash
    assert recipe.recipe_hash == _pivot_recipe(data).recipe_hash
    assert recipe.model_dump(mode="json")["recipe_hash"] == recipe.recipe_hash
    assert recipe.recipe_hash != _pivot_recipe(data).model_copy(
        update={"source_hash": "c" * 64}
    ).recipe_hash

    invalid = recipe.model_dump(mode="json")
    invalid["output_mode"] = OutputMode.RECIPE_ONLY.value
    with pytest.raises(ValidationError, match="recipe-only"):
        PivotRecipe.model_validate(invalid)


def test_pivot_artifact_hash_and_execution_result_round_trip() -> None:
    data = _pivot_data()
    recipe = _pivot_recipe(data)
    artifact = PivotArtifact(
        sheet_name="Pivot Summary",
        anchor_cell="$A$1",
        recipe=recipe,
        row_count=data.row_count,
        column_count=data.column_count,
        cell_count=data.cell_count,
        recipe_path="pivot.recipe.json",
    )

    assert artifact.recipe_hash == recipe.recipe_hash
    assert artifact.artifact_hash == PivotArtifact(
        sheet_name="Pivot Summary",
        anchor_cell="$A$1",
        recipe=recipe,
        row_count=data.row_count,
        column_count=data.column_count,
        cell_count=data.cell_count,
        recipe_path="pivot.recipe.json",
    ).artifact_hash

    result = ExecutionResult(
        status=ExecutionStatus.OK,
        message="pivot summary written",
        pivot=artifact,
    )
    restored = ExecutionResult.model_validate(result.model_dump(mode="json"))
    assert restored == result
    assert restored.pivot is not None
    assert restored.pivot.artifact_hash == artifact.artifact_hash

    with pytest.raises(ValidationError, match="A1-style"):
        PivotArtifact(
            sheet_name="Pivot Summary",
            anchor_cell="A0",
            recipe=recipe,
            cell_count=recipe.cell_count,
        )
    with pytest.raises(ValidationError, match="must match the recipe"):
        PivotArtifact(
            sheet_name="Pivot Summary",
            anchor_cell="A1",
            recipe=recipe,
            cell_count=recipe.cell_count + 1,
        )
    with pytest.raises(ValidationError, match="rectangular grid"):
        PivotArtifact(
            sheet_name="Pivot Summary",
            anchor_cell="A1",
            recipe=recipe,
            row_count=1,
            column_count=2,
            cell_count=recipe.cell_count,
        )
