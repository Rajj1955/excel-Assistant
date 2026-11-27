"""Checkpoint 3B4: writer-only Phase 3 chart materialisation and safety."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart
from openpyxl.packaging.custom import StringProperty
from pydantic import ValidationError

from excel_assistant.config import AppConfig
from excel_assistant.errors import ConfigurationError, ExecutionError
from excel_assistant.execution.writer import (
    _CHART_HELPER_MARKER,
    _CHART_HELPER_MARKER_CELL,
    _CHART_HELPER_PROPERTY,
    _chart_helper_provenance,
    resolve_output_path,
    write_execution_result,
)
from excel_assistant.schemas.execution import AuditEntry, ChartData, ChartSeries
from excel_assistant.schemas.plan import ChartType

pytestmark = pytest.mark.unit


def _audit(query: str) -> AuditEntry:
    return AuditEntry(
        query=query,
        plan_id="plan-chart",
        ast_hash="a" * 64,
        source_path="source.xlsx",
    )


def _source(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["department", "salary"])
    sheet.append(["IT", 100])
    workbook.save(path)
    return path.resolve()


def _chart_data(
    chart_type: ChartType = ChartType.COLUMN,
    *,
    value_headers: tuple[str, ...] = ("salary",),
    columns: tuple[tuple[float | None, ...], ...] = ((100.0, 80.0),),
    categories: tuple[str | int | float | bool | None, ...] = ("IT", "HR"),
) -> ChartData:
    return ChartData(
        node_id="chart1",
        chart_type=chart_type,
        title="Pay by Team",
        source_sheet="Employees",
        category_header="department",
        categories=categories,
        value_headers=value_headers,
        series=tuple(
            ChartSeries(name=header, values=column)
            for header, column in zip(value_headers, columns)
        ),
    )


@pytest.mark.parametrize(
    (
        "chart_type",
        "expected_class",
        "expected_bar_type",
        "value_headers",
        "columns",
    ),
    [
        (ChartType.BAR, BarChart, "bar", ("salary",), ((100.0, 80.0),)),
        (ChartType.COLUMN, BarChart, "col", ("salary",), ((100.0, 80.0),)),
        (ChartType.LINE, LineChart, None, ("salary",), ((100.0, 80.0),)),
        (ChartType.PIE, PieChart, None, ("salary",), ((100.0, 80.0),)),
        (ChartType.DOUGHNUT, DoughnutChart, None, ("salary",), ((100.0, 80.0),)),
        (
            ChartType.AREA,
            AreaChart,
            None,
            ("salary", "bonus"),
            ((100.0, 80.0), (10.0, 20.0)),
        ),
    ],
)
def test_writer_creates_real_chart_with_verified_data_references(
    config: AppConfig,
    tmp_path: Path,
    chart_type: ChartType,
    expected_class: type,
    expected_bar_type: str | None,
    value_headers: tuple[str, ...],
    columns: tuple[tuple[float | None, ...], ...],
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = hashlib.sha256(source.read_bytes()).hexdigest()

    outcome = write_execution_result(
        source,
        _audit("create a chart"),
        config=config,
        chart=_chart_data(
            chart_type, value_headers=value_headers, columns=columns
        ),
    )

    assert outcome.chart_written is True
    assert outcome.formula_written is False
    assert outcome.table_written is False
    assert hashlib.sha256(source.read_bytes()).hexdigest() == before

    written = load_workbook(outcome.output_path)
    try:
        helper = written[config.write.chart_sheet_name]
        expected_headers = ("department", *value_headers)
        assert [
            helper.cell(row=1, column=index).value
            for index in range(1, len(expected_headers) + 1)
        ] == list(expected_headers)
        assert [helper.cell(row=row, column=1).value for row in (2, 3)] == [
            "IT",
            "HR",
        ]
        for column_index, column in enumerate(columns, start=2):
            assert [
                helper.cell(row=row, column=column_index).value for row in (2, 3)
            ] == list(column)

        assert len(helper._charts) == 1  # noqa: SLF001 - openpyxl chart container
        chart = helper._charts[0]  # noqa: SLF001
        assert isinstance(chart, expected_class)
        if expected_bar_type is not None:
            assert chart.type == expected_bar_type
        assert len(chart.series) == len(columns)
        assert config.write.chart_sheet_name in chart.series[0].val.numRef.f
        assert "$B$2:$B$3" in chart.series[0].val.numRef.f
        assert "$A$2:$A$3" in chart.series[0].cat.numRef.f
        if len(columns) > 1:
            assert "$C$2:$C$3" in chart.series[1].val.numRef.f
        if chart_type in {ChartType.PIE, ChartType.DOUGHNUT}:
            assert not hasattr(chart, "x_axis")
            assert not hasattr(chart, "y_axis")
        elif chart_type is ChartType.AREA:
            assert chart.x_axis is not None
            assert chart.y_axis is not None
        else:
            assert chart.x_axis.title is not None
            assert chart.y_axis.title is not None

        assert helper[_CHART_HELPER_MARKER_CELL].value == _CHART_HELPER_MARKER
        provenance = next(
            item
            for item in written.custom_doc_props.props
            if item.name == _CHART_HELPER_PROPERTY
        )
        assert provenance.value == _chart_helper_provenance(
            config.write.chart_sheet_name
        )
    finally:
        written.close()


def _config_with_chart_sheet(config: AppConfig, name: str) -> AppConfig:
    """Build a config bypassing model validators to test writer-level guards."""

    write = config.write.model_copy(update={"chart_sheet_name": name})
    return config.model_copy(update={"write": write})


def _source_with_sheet(
    path: Path,
    sheet_name: str,
    *,
    headers: tuple[str, ...] = ("owner", "notes"),
    row: tuple[str, ...] = ("owner-value", "note-value"),
    marker: bool = False,
    provenance: str | None = None,
) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["department", "salary"])
    sheet.append(["IT", 100])
    existing = workbook.create_sheet(sheet_name)
    existing.append(list(headers))
    existing.append(list(row))
    if marker:
        existing[_CHART_HELPER_MARKER_CELL] = _CHART_HELPER_MARKER
    if provenance is not None:
        workbook.custom_doc_props.append(
            StringProperty(name=_CHART_HELPER_PROPERTY, value=provenance)
        )
    workbook.save(path)
    return path.resolve()


@pytest.mark.parametrize("configured_name", ["Assistant Charts", "assistant charts"])
def test_writer_rejects_source_sheet_collision_without_replacing_it(
    config: AppConfig,
    tmp_path: Path,
    configured_name: str,
) -> None:
    source = _source_with_sheet(tmp_path / "book.xlsx", "Assistant Charts")
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    active = _config_with_chart_sheet(config, configured_name)

    with pytest.raises(ConfigurationError, match="collides with an existing worksheet"):
        write_execution_result(
            source,
            _audit("create a chart"),
            config=active,
            chart=_chart_data(),
        )

    assert hashlib.sha256(source.read_bytes()).hexdigest() == before
    assert not resolve_output_path(source, active).exists()
    written = load_workbook(source)
    try:
        assert "Assistant Charts" in written.sheetnames
        assert written["Assistant Charts"]["A1"].value == "owner"
    finally:
        written.close()


def test_writer_preserves_matching_header_user_sheet_without_provenance(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source_with_sheet(
        tmp_path / "book.xlsx",
        config.write.chart_sheet_name,
        headers=("department", "salary"),
        row=("KEEP", "999"),
    )
    before = hashlib.sha256(source.read_bytes()).hexdigest()

    with pytest.raises(ConfigurationError, match="collides with an existing worksheet"):
        write_execution_result(
            source,
            _audit("create a chart"),
            config=config,
            chart=_chart_data(),
        )

    assert hashlib.sha256(source.read_bytes()).hexdigest() == before
    assert not resolve_output_path(source, config).exists()
    written = load_workbook(source)
    try:
        helper = written[config.write.chart_sheet_name]
        assert helper["A1"].value == "department"
        assert helper["A2"].value == "KEEP"
        assert helper["B2"].value == "999"
        assert helper[_CHART_HELPER_MARKER_CELL].value is None
    finally:
        written.close()


def test_writer_preserves_matching_header_and_marker_without_provenance(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source_with_sheet(
        tmp_path / "book.xlsx",
        config.write.chart_sheet_name,
        headers=("department", "salary"),
        row=("KEEP", "999"),
        marker=True,
    )

    with pytest.raises(ConfigurationError, match="collides with an existing worksheet"):
        write_execution_result(
            source,
            _audit("create a chart"),
            config=config,
            chart=_chart_data(),
        )

    written = load_workbook(source)
    try:
        helper = written[config.write.chart_sheet_name]
        assert helper["A2"].value == "KEEP"
    finally:
        written.close()


def test_writer_preserves_matching_header_and_provenance_without_marker(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source_with_sheet(
        tmp_path / "book.xlsx",
        config.write.chart_sheet_name,
        headers=("department", "salary"),
        row=("KEEP", "999"),
        provenance=_chart_helper_provenance(config.write.chart_sheet_name),
    )

    with pytest.raises(ConfigurationError, match="collides with an existing worksheet"):
        write_execution_result(
            source,
            _audit("create a chart"),
            config=config,
            chart=_chart_data(),
        )

    written = load_workbook(source)
    try:
        helper = written[config.write.chart_sheet_name]
        assert helper["A2"].value == "KEEP"
    finally:
        written.close()


@pytest.mark.parametrize(
    "configured_name",
    ["Assistant Results", "assistant results", "Assistant Table", "ASSISTANT TABLE"],
)
def test_writer_rejects_other_helper_sheet_collisions(
    config: AppConfig,
    tmp_path: Path,
    configured_name: str,
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    active = _config_with_chart_sheet(config, configured_name)

    with pytest.raises(ConfigurationError, match="must differ from the results and table"):
        write_execution_result(
            source,
            _audit("create a chart"),
            config=active,
            chart=_chart_data(),
        )

    assert hashlib.sha256(source.read_bytes()).hexdigest() == before
    assert not resolve_output_path(source, active).exists()


def test_writer_replaces_prior_helper_sheet_case_insensitively(
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source = _source(tmp_path / "book.xlsx")
    first = write_execution_result(
        source,
        _audit("create a chart"),
        config=config,
        chart=_chart_data(),
    )
    active = _config_with_chart_sheet(config, "assistant charts")

    second = write_execution_result(
        first.output_path,
        _audit("create another chart"),
        config=active,
        chart=_chart_data(),
    )

    assert "chart-sheet-replaced" in second.warnings
    written = load_workbook(second.output_path)
    try:
        helper = written["assistant charts"]
        assert len(helper._charts) == 1  # noqa: SLF001
        assert helper[_CHART_HELPER_MARKER_CELL].value == _CHART_HELPER_MARKER
        provenance = next(
            item
            for item in written.custom_doc_props.props
            if item.name == _CHART_HELPER_PROPERTY
        )
        assert provenance.value == _chart_helper_provenance("assistant charts")
    finally:
        written.close()


def test_writer_replaces_existing_helper_sheet_with_warning(
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source = _source(tmp_path / "book.xlsx")

    outcome = write_execution_result(
        source,
        _audit("create a chart"),
        config=config,
        chart=_chart_data(),
    )
    second = write_execution_result(
        outcome.output_path,
        _audit("create another chart"),
        config=config,
        chart=_chart_data(),
    )

    assert "chart-sheet-replaced" in second.warnings
    written = load_workbook(second.output_path)
    try:
        helper = written[config.write.chart_sheet_name]
        assert len(helper._charts) == 1  # noqa: SLF001
        assert helper["A2"].value == "IT"
        assert helper[_CHART_HELPER_MARKER_CELL].value == _CHART_HELPER_MARKER
    finally:
        written.close()


@pytest.mark.parametrize("chart_type", [ChartType.PIE, ChartType.DOUGHNUT])
def test_writer_boundary_rejects_multi_series_single_series_types(
    config: AppConfig, tmp_path: Path, chart_type: ChartType
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    invalid = _chart_data(
        ChartType.COLUMN,
        value_headers=("salary", "bonus"),
        columns=((100.0, 80.0), (10.0, 20.0)),
    ).model_copy(update={"chart_type": chart_type})

    with pytest.raises(
        ExecutionError, match=f"{chart_type.value} charts require exactly one value series"
    ):
        write_execution_result(
            source,
            _audit("create a chart"),
            config=config,
            chart=invalid,
        )

    assert hashlib.sha256(source.read_bytes()).hexdigest() == before
    assert not resolve_output_path(source, config).exists()


def test_writer_boundary_rejects_scatter_without_writing(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    invalid = _chart_data().model_copy(update={"chart_type": ChartType.SCATTER})

    with pytest.raises(ExecutionError, match="does not support scatter charts"):
        write_execution_result(
            source,
            _audit("create a chart"),
            config=config,
            chart=invalid,
        )

    assert not resolve_output_path(source, config).exists()


def test_writer_preserves_blank_values_from_uncached_formulas(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")

    outcome = write_execution_result(
        source,
        _audit("create a chart"),
        config=config,
        chart=_chart_data(columns=((100.0, None),)),
    )

    written = load_workbook(outcome.output_path)
    try:
        helper = written[config.write.chart_sheet_name]
        assert helper["B2"].value == 100
        assert helper["B3"].value is None
        assert len(helper._charts) == 1  # noqa: SLF001
    finally:
        written.close()
    assert not any("zero" in warning.casefold() for warning in outcome.warnings)


def test_writer_never_accepts_excel_error_series_values(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = hashlib.sha256(source.read_bytes()).hexdigest()

    with pytest.raises(ValidationError):
        ChartData(
            node_id="chart1",
            chart_type=ChartType.PIE,
            source_sheet="Employees",
            category_header="department",
            categories=("IT", "HR"),
            value_headers=("salary",),
            series=(ChartSeries(name="salary", values=("#DIV/0!", 80.0)),),
        )

    assert hashlib.sha256(source.read_bytes()).hexdigest() == before
    assert not resolve_output_path(source, config).exists()


def test_writer_rejects_cached_error_category_without_creating_helper_sheet(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = hashlib.sha256(source.read_bytes()).hexdigest()

    with pytest.raises(ExecutionError, match="cached Excel error"):
        write_execution_result(
            source,
            _audit("create a chart"),
            config=config,
            chart=_chart_data(categories=("#DIV/0!", "HR")),
        )

    assert hashlib.sha256(source.read_bytes()).hexdigest() == before
    assert not resolve_output_path(source, config).exists()
    written = load_workbook(source)
    try:
        assert config.write.chart_sheet_name not in written.sheetnames
        assert written["Employees"]["A2"].value == "IT"
    finally:
        written.close()
