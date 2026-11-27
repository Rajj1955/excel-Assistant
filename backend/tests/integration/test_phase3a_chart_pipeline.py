"""Phase 3A: end-to-end static chart pipeline and workbook consistency."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant.config import AppConfig, OrchestrationConfig, PhaseConfig
from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import ResponseStatus

pytestmark = pytest.mark.integration

QUERY = 'column chart of salary by department with title "Pay by Team"'


def _config(config: AppConfig, *, phase: int = 3) -> AppConfig:
    return config.model_copy(
        update={
            "phase": PhaseConfig(current_phase=phase),
            "orchestration": OrchestrationConfig(semantic_enabled=False),
        }
    )


def _workbook(tmp_path: Path) -> Path:
    path = tmp_path / "payroll.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["department", "salary"])
    for row in (("IT", 100), ("HR", 80), ("Ops", 60)):
        sheet.append(row)
    workbook.save(path)
    return path


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_chart_query_writes_workbook_and_reports_matching_metadata(
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source = _workbook(tmp_path)
    before = _sha256(source)
    active = _config(config)

    response = run_query(QUERY, source, config=active)

    assert response.status is ResponseStatus.OK, response.model_dump(mode="json")
    execution = response.data["execution"]
    assert execution["status"] == "ok"
    assert execution.get("validation") is None
    metadata = execution["chart"]
    assert metadata["chart_type"] == "column"
    assert metadata["title"] == "Pay by Team"
    assert metadata["source_sheet"] == "Employees"
    assert metadata["sheet_name"] == active.write.chart_sheet_name
    assert metadata["anchor_cell"] == active.write.chart_anchor_cell
    assert metadata["category_header"] == "department"
    assert metadata["value_headers"] == ["salary"]
    assert metadata["series_count"] == 1
    assert metadata["row_count"] == 3
    assert _sha256(source) == before

    output = Path(execution["output_path"])
    written = load_workbook(output)
    try:
        helper = written[metadata["sheet_name"]]
        assert helper["A1"].value == "department"
        assert helper["B1"].value == "salary"
        assert [helper.cell(row=row, column=1).value for row in (2, 3, 4)] == [
            "IT",
            "HR",
            "Ops",
        ]
        assert len(helper._charts) == 1  # noqa: SLF001
        anchor = helper._charts[0].anchor  # noqa: SLF001
        assert anchor._from.col == 4  # noqa: SLF001 - E column
        assert anchor._from.row == 1  # noqa: SLF001 - row 2
    finally:
        written.close()


def test_chart_query_remains_phase_gated_at_phase_two(
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source = _workbook(tmp_path)
    before = _sha256(source)

    response = run_query(QUERY, source, config=_config(config, phase=2))

    assert response.status is ResponseStatus.UNSUPPORTED
    assert _sha256(source) == before
    assert "requires phase 3" in response.message


def test_repeated_chart_pipeline_runs_are_deterministic(
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source = _workbook(tmp_path)
    active = _config(config)

    first = run_query(QUERY, source, config=active, session_id="first")
    second = run_query(QUERY, source, config=active, session_id="second")

    assert first.status is ResponseStatus.OK
    assert second.status is ResponseStatus.OK
    first_execution = first.data["execution"]
    second_execution = second.data["execution"]
    assert first_execution["chart"] == second_execution["chart"]
    assert first.data["plan_hash"] == second.data["plan_hash"]
    assert first_execution["audit"]["plan_id"] == second_execution["audit"]["plan_id"]
