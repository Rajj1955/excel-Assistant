"""Real Excel COM checks for generated Phase 2 lookup formulas.

The unit tests assert formula text and independent evaluation. This module
verifies that generated guards also evaluate correctly when Excel receives
them through normal ``.Formula`` entry and dynamic-array ``.Formula2`` entry.
Excel is driven through a short-lived PowerShell COM process so no COM objects
are retained by pytest. The module skips when Windows PowerShell is missing;
it does not substitute a different calculation engine.
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.enums import FormulaCompatibility
from excel_assistant.formula.generator import generate_formula
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.plan import (
    EmitKind,
    EmitNode,
    FieldRef,
    LookupMode,
    LookupNode,
    OperationPlan,
    ScanNode,
)
from excel_assistant.schemas.workbook import ColumnType, WorkbookSchema
from tests.planning_helpers import make_column, make_schema

pytestmark = pytest.mark.integration

SHEET = "Employees"
ENTRY_MODES = ("Formula", "Formula2")
HEADERS = ("id", "name", "amount")

_EXCEL_SCRIPT = r"""
param([Parameter(Mandatory = $true)][string]$PayloadPath)

$ErrorActionPreference = 'Stop'
$payload = Get-Content -Raw -Encoding UTF8 $PayloadPath | ConvertFrom-Json
$excel = $null
$workbook = $null
$sheet = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)
    $sheet.Name = 'Employees'

    $headers = @('id', 'name', 'amount')
    for ($column = 1; $column -le $headers.Count; $column++) {
        $sheet.Cells.Item(1, $column).Value2 = $headers[$column - 1]
    }

    foreach ($row in $payload.rows) {
        $rowNumber = [int]$row.index
        for ($offset = 0; $offset -lt $row.values.Count; $offset++) {
            $value = $row.values[$offset]
            if ($null -eq $value) { continue }
            $cell = $sheet.Cells.Item($rowNumber, $offset + 1)
            if ($value -is [string] -and $value.StartsWith('=')) {
                $cell.Formula = $value
            } elseif ($value -is [string]) {
                $cell.NumberFormat = '@'
                $cell.Value2 = $value
            } elseif ($value -is [bool]) {
                $cell.Value2 = [bool]$value
            } else {
                $cell.Value2 = [double]$value
            }
        }
    }

    for ($offset = 0; $offset -lt $payload.entries.Count; $offset++) {
        $cell = $sheet.Cells.Item(20, 4 + $offset)
        $entry = $payload.entries[$offset]
        if ($entry.mode -eq 'Formula') {
            $cell.Formula = $entry.formula
        } else {
            $cell.Formula2 = $entry.formula
        }
    }

    $excel.CalculateFullRebuild()
    for ($offset = 0; $offset -lt $payload.entries.Count; $offset++) {
        Write-Output ('RESULT:' + [string]$sheet.Cells.Item(20, 4 + $offset).Text)
    }
} finally {
    if ($workbook -ne $null) { $workbook.Close($false) | Out-Null }
    if ($excel -ne $null) { $excel.Quit() | Out-Null }
    foreach ($comObject in @($sheet, $workbook, $excel)) {
        if ($comObject -ne $null) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($comObject)
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""


@pytest.fixture
def phase2_config(config: AppConfig) -> AppConfig:
    return config.model_copy(
        update={"phase": config.phase.model_copy(update={"current_phase": 2})}
    )


def _schema(types: dict[str, ColumnType]) -> WorkbookSchema:
    definitions = (("A", "id"), ("B", "name"), ("C", "amount"))
    return make_schema(
        columns=tuple(
            make_column(
                letter, header, types.get(letter, ColumnType.TEXT), index=index
            )
            for index, (letter, header) in enumerate(definitions)
        )
    )


def _field(letter: str) -> FieldRef:
    return FieldRef(
        key=f"{SHEET}!{letter}",
        sheet=SHEET,
        header=HEADERS[ord(letter) - ord("A")],
    )


def _legacy(config: AppConfig) -> AppConfig:
    return config.model_copy(
        update={
            "formula": config.formula.model_copy(
                update={"compatibility": FormulaCompatibility.LEGACY}
            )
        }
    )


def _formula(
    config: AppConfig,
    schema: WorkbookSchema,
    mode: LookupMode,
    value: object,
    *,
    key: str = "A",
    return_column: str = "B",
) -> str:
    nodes = (
        ScanNode(id="scan1", sheet=SHEET),
        LookupNode(
            id="lookup1",
            mode=mode,
            lookup_value=value,  # type: ignore[arg-type]
            lookup_field=_field(key),
            return_field=_field(return_column),
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
    )
    plan = validate_plan(
        OperationPlan.from_nodes(list(nodes), query="excel formula probe"),  # type: ignore[arg-type]
        config,
        schema,
    )
    spec = generate_formula(plan, schema, config)
    assert spec is not None
    return spec.formula


def _entries(formulas: tuple[str, ...]) -> tuple[dict[str, str], ...]:
    return tuple(
        {"mode": entry_mode, "formula": formula}
        for formula in formulas
        for entry_mode in ENTRY_MODES
    )


def _excel_results(
    tmp_path: Path,
    rows: tuple[tuple[object, ...], ...],
    entries: tuple[dict[str, str], ...],
) -> tuple[str, ...]:
    powershell = shutil.which("powershell")
    if sys.platform != "win32" or powershell is None:
        pytest.skip("Excel COM checks require Windows PowerShell")

    payload = {
        "rows": [
            {"index": index, "values": list(row)}
            for index, row in enumerate(rows, start=2)
        ],
        "entries": list(entries),
    }
    payload_path = tmp_path / "excel_lookup_payload.json"
    script_path = tmp_path / "excel_lookup_probe.ps1"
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
        timeout=180,
        check=False,
    )
    if completed.returncode != 0:
        raise AssertionError(
            "Excel COM probe failed: "
            f"returncode={completed.returncode}\n{completed.stderr}"
        )
    results = tuple(
        line.split(":", 1)[1]
        for line in completed.stdout.splitlines()
        if line.startswith("RESULT:")
    )
    assert len(results) == len(entries)
    return results


def test_excel_entry_modes_match_for_all_lookup_methods(
    tmp_path: Path,
    phase2_config: AppConfig,
) -> None:
    schema = _schema({"A": ColumnType.TEXT, "B": ColumnType.NUMERIC})
    formulas = tuple(
        _formula(phase2_config, schema, mode, "Ann") for mode in LookupMode
    )
    # Row 2 is a real #N/A error key; row 3 is lower-case text. Both must be
    # handled the same way by the generated guard and by Excel's lookup call.
    rows = (
        ("=NA()", 999),
        ("ann", 100),
        ("bob", 90),
    )

    results = _excel_results(tmp_path, rows, _entries(formulas))

    assert results == ("100",) * len(results)


def test_excel_legacy_profile_formulas_are_entry_mode_independent(
    tmp_path: Path,
    phase2_config: AppConfig,
) -> None:
    legacy = _legacy(phase2_config)
    schema = _schema({"A": ColumnType.TEXT, "B": ColumnType.NUMERIC})
    formulas = tuple(
        _formula(legacy, schema, mode, "Ann")
        for mode in (LookupMode.VLOOKUP, LookupMode.INDEX_MATCH)
    )
    rows = (("Ann", 100), ("bob", 90))

    results = _excel_results(tmp_path, rows, _entries(formulas))

    assert results == ("100",) * len(results)


@pytest.mark.parametrize(
    ("rows", "expected"),
    [
        ((("Ann", 100), ("ann", 200)), "#VALUE!"),
        ((("bob", 90),), "#N/A"),
        ((("Ann", None),), ""),
        ((("Ann", "=1/0"),), "#DIV/0!"),
    ],
)
def test_excel_guard_outcomes_match_evaluator_semantics(
    tmp_path: Path,
    phase2_config: AppConfig,
    rows: tuple[tuple[object, ...], ...],
    expected: str,
) -> None:
    schema = _schema({"A": ColumnType.TEXT, "B": ColumnType.NUMERIC})
    formulas = tuple(
        _formula(phase2_config, schema, mode, "Ann") for mode in LookupMode
    )

    results = _excel_results(tmp_path, rows, _entries(formulas))

    assert results == (expected,) * len(results)


def test_excel_numeric_guard_rejects_text_number_keys(
    tmp_path: Path,
    phase2_config: AppConfig,
) -> None:
    schema = _schema({"A": ColumnType.NUMERIC, "B": ColumnType.NUMERIC})
    formulas = tuple(
        _formula(phase2_config, schema, mode, 101) for mode in LookupMode
    )
    rows = (("101", 999), (101, 100))

    results = _excel_results(tmp_path, rows, _entries(formulas))

    assert results == ("100",) * len(results)


def test_excel_date_and_boolean_guards_match(
    tmp_path: Path,
    phase2_config: AppConfig,
) -> None:
    schema = _schema(
        {
            "A": ColumnType.DATE,
            "B": ColumnType.BOOLEAN,
            "C": ColumnType.NUMERIC,
        }
    )
    formulas = (
        _formula(
            phase2_config,
            schema,
            LookupMode.VLOOKUP,
            "2024-01-05",
            return_column="C",
        ),
        _formula(
            phase2_config,
            schema,
            LookupMode.INDEX_MATCH,
            True,
            key="B",
            return_column="C",
        ),
    )
    rows = (("=DATE(2024,1,5)", True, 100),)

    results = _excel_results(tmp_path, rows, _entries(formulas))

    assert results == ("100",) * len(results)
