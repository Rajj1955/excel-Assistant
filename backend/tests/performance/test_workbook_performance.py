"""Performance smoke test for schema extraction.

The budget is intentionally generous: this guards against accidental
quadratic work or per-cell file I/O, not against machine-to-machine variance.
"""

from __future__ import annotations

import time
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_assistant.workbook import load_workbook_schema

pytestmark = pytest.mark.performance

ROWS = 5_000
COLUMNS = 8
TIME_BUDGET_SECONDS = 20.0


def test_schema_extraction_scales_to_five_thousand_rows(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Large"
    worksheet.append(
        ["ID", "Name", "Department", "Salary", "Start", "Active", "Score", "Notes"]
    )
    for row in range(2, ROWS + 2):
        worksheet.append(
            [
                row - 1,
                f"Employee {row}",
                "IT" if row % 2 else "HR",
                50_000 + row,
                None,
                True,
                row / 3,
                "sample note",
            ]
        )
    path = tmp_path / "large.xlsx"
    workbook.save(path)
    workbook.close()

    started = time.perf_counter()
    schema = load_workbook_schema(str(path))
    elapsed = time.perf_counter() - started

    sheet = schema.sheets[0]
    assert sheet.row_count == ROWS
    assert sheet.column_count == COLUMNS
    assert schema.is_reliable is True
    assert elapsed < TIME_BUDGET_SECONDS, (
        f"schema extraction took {elapsed:.2f}s for {ROWS}x{COLUMNS}; "
        f"budget is {TIME_BUDGET_SECONDS:.0f}s"
    )
