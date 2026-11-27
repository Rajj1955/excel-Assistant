"""Real Excel COM persistence and rendering checks for Phase 3B4 charts.

Openpyxl assertions prove which chart class and references were written. This
module additionally asks Excel to open the generated workbook, save it through
Excel, reopen it, report the persisted chart type and series formulas, and
export the chart to PNG. Excel is driven through a short-lived PowerShell COM
process so no COM objects are retained by pytest. The module skips with an
explicit reason when Windows PowerShell or Excel COM is unavailable.
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart

from excel_assistant.config import AppConfig
from excel_assistant.execution.writer import (
    _CHART_HELPER_MARKER,
    _CHART_HELPER_MARKER_CELL,
    _CHART_HELPER_PROPERTY,
    _chart_helper_provenance,
    write_execution_result,
)
from excel_assistant.schemas.execution import AuditEntry, ChartData, ChartSeries
from excel_assistant.schemas.plan import ChartType

pytestmark = pytest.mark.integration

SHEET = "Employees"

_EXCEL_SCRIPT = r"""
param([Parameter(Mandatory = $true)][string]$PayloadPath)

$ErrorActionPreference = 'Stop'
$payload = Get-Content -Raw -Encoding UTF8 $PayloadPath | ConvertFrom-Json
$excel = $null
$workbook = $null
$sheet = $null
$chartObject = $null
$chart = $null
$reopened = $null
$reopenedSheet = $null
$reopenedChartObject = $null
$reopenedChart = $null
try {
    try {
        $excel = New-Object -ComObject Excel.Application
    } catch {
        Write-Output ('SKIP:Excel COM unavailable: ' + $_.Exception.Message)
        exit 0
    }

    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $excel.EnableEvents = $false

    $workbook = $excel.Workbooks.Open($payload.writtenPath)
    $sheet = $workbook.Worksheets.Item($payload.chartSheetName)
    $chartObjects = $sheet.ChartObjects()
    if ($chartObjects.Count -ne 1) {
        throw ('Expected one chart object, found ' + $chartObjects.Count)
    }
    $chartObject = $chartObjects.Item(1)
    $chart = $chartObject.Chart
    $initialChartType = [int]$chart.ChartType
    $initialSeriesCount = [int]$chart.SeriesCollection().Count
    $initialSeriesFormulas = @()
    for ($index = 1; $index -le $initialSeriesCount; $index++) {
        $initialSeriesFormulas += [string]$chart.SeriesCollection($index).Formula
    }

    if (Test-Path -LiteralPath $payload.savedPath) {
        Remove-Item -LiteralPath $payload.savedPath -Force
    }
    if (Test-Path -LiteralPath $payload.exportedPath) {
        Remove-Item -LiteralPath $payload.exportedPath -Force
    }
    $workbook.SaveAs($payload.savedPath, 51)
    $workbook.Close($false)
    $workbook = $null

    $reopened = $excel.Workbooks.Open($payload.savedPath)
    $reopenedSheet = $reopened.Worksheets.Item($payload.chartSheetName)
    $reopenedChartObjects = $reopenedSheet.ChartObjects()
    if ($reopenedChartObjects.Count -ne 1) {
        throw ('Expected one persisted chart object, found ' + $reopenedChartObjects.Count)
    }
    $reopenedChartObject = $reopenedChartObjects.Item(1)
    $reopenedChart = $reopenedChartObject.Chart
    $savedChartType = [int]$reopenedChart.ChartType
    $savedSeriesCount = [int]$reopenedChart.SeriesCollection().Count
    $savedSeriesFormulas = @()
    for ($index = 1; $index -le $savedSeriesCount; $index++) {
        $savedSeriesFormulas += [string]$reopenedChart.SeriesCollection($index).Formula
    }
    [void]$reopenedChart.Export($payload.exportedPath, 'PNG')
    $exportedBytes = 0
    if (Test-Path -LiteralPath $payload.exportedPath) {
        $exportedBytes = [int](Get-Item -LiteralPath $payload.exportedPath).Length
    }

    $result = @{
        initialChartType = $initialChartType
        initialSeriesCount = $initialSeriesCount
        initialSeriesFormulas = @($initialSeriesFormulas)
        savedChartType = $savedChartType
        savedSeriesCount = $savedSeriesCount
        savedSeriesFormulas = @($savedSeriesFormulas)
        exportedBytes = $exportedBytes
    }
    Write-Output ('RESULT:' + ($result | ConvertTo-Json -Compress))
} finally {
    if ($reopened -ne $null) { $reopened.Close($false) | Out-Null }
    if ($workbook -ne $null) { $workbook.Close($false) | Out-Null }
    if ($excel -ne $null) { $excel.Quit() | Out-Null }
    foreach ($comObject in @(
        $sheet, $chart, $chartObject, $reopenedSheet, $reopenedChart,
        $reopenedChartObject, $workbook, $reopened, $excel
    )) {
        if ($comObject -ne $null) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($comObject)
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""


def _audit() -> AuditEntry:
    return AuditEntry(
        query="create a chart",
        plan_id="plan-chart-com",
        ast_hash="a" * 64,
        source_path="source.xlsx",
    )


def _source(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["department", "salary", "bonus"])
    sheet.append(["IT", 100, 10])
    sheet.append(["HR", 80, 20])
    workbook.save(path)
    return path.resolve()


def _chart_data(
    chart_type: ChartType,
    value_headers: tuple[str, ...],
    columns: tuple[tuple[float, ...], ...],
) -> ChartData:
    return ChartData(
        node_id="chart1",
        chart_type=chart_type,
        title="Pay by Team",
        source_sheet=SHEET,
        category_header="department",
        categories=("IT", "HR"),
        value_headers=value_headers,
        series=tuple(
            ChartSeries(name=header, values=column)
            for header, column in zip(value_headers, columns)
        ),
    )


def _excel_probe(tmp_path: Path, written_path: Path, sheet_name: str) -> dict[str, object]:
    powershell = shutil.which("powershell")
    if sys.platform != "win32" or powershell is None:
        pytest.skip("Excel COM checks require Windows PowerShell")

    saved_path = tmp_path / "excel-saved.xlsx"
    exported_path = tmp_path / "chart-render.png"
    payload_path = tmp_path / "excel-chart-payload.json"
    script_path = tmp_path / "excel-chart-probe.ps1"
    payload = {
        "writtenPath": str(written_path),
        "savedPath": str(saved_path),
        "exportedPath": str(exported_path),
        "chartSheetName": sheet_name,
    }
    payload_path.write_text(json.dumps(payload), encoding="utf-8")
    script_path.write_text(_EXCEL_SCRIPT, encoding="utf-8")

    completed = subprocess.run(
        [
            powershell,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(script_path),
            str(payload_path),
        ],
        capture_output=True,
        text=True,
        timeout=240,
        check=False,
    )
    if completed.returncode != 0:
        raise AssertionError(
            "Excel COM chart probe failed: "
            f"returncode={completed.returncode}\n{completed.stderr}"
        )

    lines = completed.stdout.splitlines()
    for line in lines:
        if line.startswith("SKIP:"):
            pytest.skip(line.split(":", 1)[1].strip())
    results = [
        json.loads(line.split(":", 1)[1])
        for line in lines
        if line.startswith("RESULT:")
    ]
    assert len(results) == 1, completed.stdout
    result = results[0]
    result["savedPath"] = str(saved_path)
    return result


def _formula_tuple(value: object) -> tuple[str, ...]:
    """Normalize a one-element PowerShell array that JSON may flatten."""

    if isinstance(value, str):
        return (value,)
    return tuple(str(item) for item in value)  # type: ignore[union-attr]


def _category_reference(series: Any) -> str | None:
    """Read a category reference regardless of Excel's cached representation."""

    categories = series.cat
    if categories is None:
        return None
    if categories.numRef is not None:
        return str(categories.numRef.f)
    if categories.strRef is not None:
        return str(categories.strRef.f)
    if categories.multiLvlStrRef is not None:
        return str(categories.multiLvlStrRef.f)
    return None


@pytest.mark.parametrize(
    (
        "chart_type",
        "expected_class",
        "expected_excel_type",
        "value_headers",
        "columns",
    ),
    [
        (ChartType.BAR, BarChart, 57, ("salary",), ((100.0, 80.0),)),
        (ChartType.COLUMN, BarChart, 51, ("salary",), ((100.0, 80.0),)),
        (ChartType.LINE, LineChart, 4, ("salary",), ((100.0, 80.0),)),
        (ChartType.PIE, PieChart, 5, ("salary",), ((100.0, 80.0),)),
        (ChartType.DOUGHNUT, DoughnutChart, -4120, ("salary",), ((100.0, 80.0),)),
        (
            ChartType.AREA,
            AreaChart,
            1,
            ("salary", "bonus"),
            ((100.0, 80.0), (10.0, 20.0)),
        ),
    ],
)
def test_excel_com_persists_and_renders_phase3_charts(
    config: AppConfig,
    tmp_path: Path,
    chart_type: ChartType,
    expected_class: type,
    expected_excel_type: int,
    value_headers: tuple[str, ...],
    columns: tuple[tuple[float, ...], ...],
) -> None:
    source = _source(tmp_path / "book.xlsx")
    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        chart=_chart_data(chart_type, value_headers, columns),
    )
    assert outcome.output_path is not None

    result = _excel_probe(tmp_path, Path(outcome.output_path), config.write.chart_sheet_name)

    assert result["initialChartType"] == expected_excel_type
    assert result["savedChartType"] == expected_excel_type
    assert result["initialSeriesCount"] == len(columns)
    assert result["savedSeriesCount"] == len(columns)
    assert int(result["exportedBytes"]) > 0  # type: ignore[arg-type]

    formulas = _formula_tuple(result["savedSeriesFormulas"])
    assert len(formulas) == len(columns)
    for index, formula in enumerate(formulas):
        value_column = chr(ord("B") + index)
        assert config.write.chart_sheet_name in formula
        assert "$A$2:$A$3" in formula
        assert f"${value_column}$2:${value_column}$3" in formula

    saved_path = Path(str(result["savedPath"]))
    written = load_workbook(saved_path)
    try:
        helper = written[config.write.chart_sheet_name]
        assert len(helper._charts) == 1  # noqa: SLF001 - openpyxl chart container
        persisted = helper._charts[0]  # noqa: SLF001
        assert isinstance(persisted, expected_class)
        assert len(persisted.series) == len(columns)
        for index, series in enumerate(persisted.series):
            value_column = chr(ord("B") + index)
            category_reference = _category_reference(series)
            assert category_reference is not None
            assert "$A$2:$A$3" in category_reference
            assert series.val is not None and series.val.numRef is not None
            assert f"${value_column}$2:${value_column}$3" in series.val.numRef.f
            assert series.tx is not None and series.tx.strRef is not None
            assert f"${value_column}$1" in series.tx.strRef.f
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
