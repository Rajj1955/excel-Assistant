"""Checkpoint 4: writer-only Phase 3A chart materialisation."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart

from excel_assistant.config import AppConfig
from excel_assistant.errors import ConfigurationError
from excel_assistant.execution.writer import write_execution_result, resolve_output_path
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


def _chart_data(chart_type: ChartType = ChartType.COLUMN) -> ChartData:
    return ChartData(
        node_id="chart1",
        chart_type=chart_type,
        title="Pay by Team",
        source_sheet="Employees",
        category_header="department",
        categories=("IT", "HR"),
        value_headers=("salary",),
        series=(ChartSeries(name="salary", values=(100.0, 80.0)),),
    )


@pytest.mark.parametrize(
    ("chart_type", "expected_class", "expected_bar_type"),
    [
        (ChartType.BAR, BarChart, "bar"),
        (ChartType.COLUMN, BarChart, "col"),
        (ChartType.LINE, LineChart, None),
    ],
)
def test_writer_creates_deterministic_helper_sheet_and_chart(
    config: AppConfig,
    tmp_path: Path,
    chart_type: ChartType,
    expected_class: type,
    expected_bar_type: str | None,
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = hashlib.sha256(source.read_bytes()).hexdigest()

    outcome = write_execution_result(
        source,
        _audit("create a chart"),
        config=config,
        chart=_chart_data(chart_type),
    )

    assert outcome.chart_written is True
    assert outcome.formula_written is False
    assert outcome.table_written is False
    assert hashlib.sha256(source.read_bytes()).hexdigest() == before

    written = load_workbook(outcome.output_path)
    try:
        helper = written[config.write.chart_sheet_name]
        assert [helper.cell(row=1, column=index).value for index in (1, 2)] == [
            "department",
            "salary",
        ]
        assert helper["A2"].value == "IT"
        assert helper["B2"].value == 100
        assert helper["A3"].value == "HR"
        assert helper["B3"].value == 80
        assert len(helper._charts) == 1  # noqa: SLF001 - openpyxl chart container
        chart = helper._charts[0]  # noqa: SLF001
        assert isinstance(chart, expected_class)
        if expected_bar_type is not None:
            assert chart.type == expected_bar_type
        assert chart.x_axis.title is not None
        assert chart.y_axis.title is not None
    finally:
        written.close()


def _config_with_chart_sheet(config: AppConfig, name: str) -> AppConfig:
    """Build a config bypassing model validators to test writer-level guards."""

    write = config.write.model_copy(update={"chart_sheet_name": name})
    return config.model_copy(update={"write": write})


def _source_with_sheet(path: Path, sheet_name: str) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["department", "salary"])
    sheet.append(["IT", 100])
    workbook.create_sheet(sheet_name).append(["owner", "notes"])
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
        assert "assistant charts" in written.sheetnames
        assert len(written["assistant charts"]._charts) == 1  # noqa: SLF001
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
    finally:
        written.close()
