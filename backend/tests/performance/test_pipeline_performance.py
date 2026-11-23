"""End-to-end pipeline performance smoke test.

The budget guards against accidental quadratic work across interpretation,
schema extraction, independent evaluation, formula generation and safe writing.
It is deliberately generous so it measures gross regressions rather than
machine-to-machine timing noise.
"""

from __future__ import annotations

import time
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_assistant.config import AppConfig, OrchestrationConfig
from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import ResponseStatus

pytestmark = pytest.mark.performance

ROWS = 5_000
EXPECTED_SUM = ROWS * (ROWS + 1) / 2
TIME_BUDGET_SECONDS = 30.0


def test_pipeline_processes_five_thousand_rows_within_budget(
    tmp_path: Path, config: AppConfig
) -> None:
    source = tmp_path / "large.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Employees"
    worksheet.append(["salary", "region"])
    for row in range(1, ROWS + 1):
        worksheet.append([row, "West" if row % 2 else "East"])
    workbook.save(source)
    workbook.close()

    static_config = config.model_copy(
        update={"orchestration": OrchestrationConfig(semantic_enabled=False)}
    )
    started = time.perf_counter()
    response = run_query("sum salary", source, config=static_config)
    elapsed = time.perf_counter() - started

    assert response.status is ResponseStatus.OK
    assert response.data["execution"]["value"]["value"] == EXPECTED_SUM
    assert Path(response.data["execution"]["output_path"]).exists()
    assert elapsed < TIME_BUDGET_SECONDS, (
        f"end-to-end query took {elapsed:.2f}s for {ROWS} rows; "
        f"budget is {TIME_BUDGET_SECONDS:.0f}s"
    )
