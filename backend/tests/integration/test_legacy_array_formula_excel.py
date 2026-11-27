"""Real Excel COM checks for the legacy SUMPRODUCT mask fix.

Legacy mask formulas are written as single-cell array formulas so Excel's
legacy ``.Formula`` view and dynamic-array ``.Formula2`` view both evaluate
the same stored formula. This module opens the actual writer output in Excel;
it does not replace Excel with another calculation engine.
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

from excel_assistant.config import AppConfig
from excel_assistant.enums import FormulaCompatibility
from excel_assistant.execution.writer import write_execution_result
from excel_assistant.formula.generator import generate_formula
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.execution import AuditEntry, IndependentValue
from excel_assistant.schemas.nlu import AggregateFunction, ComparisonOperator
from excel_assistant.schemas.plan import (
    AggregateNode,
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    FilterGroup,
    FilterNode,
    OperationPlan,
    ScanNode,
    WriteContent,
    WriteNode,
)
from excel_assistant.schemas.workbook import ColumnType, WorkbookSchema
from excel_assistant.workbook import load_workbook_schema

pytestmark = pytest.mark.integration

SHEET = "Employees"

_EXCEL_SCRIPT = r"""
param([Parameter(Mandatory = $true)][string]$PayloadPath)

$ErrorActionPreference = 'Stop'
$payload = Get-Content -Raw -Encoding UTF8 $PayloadPath | ConvertFrom-Json
$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    foreach ($item in $payload.items) {
        $workbook = $null
        $sheet = $null
        $cell = $null
        try {
            $workbook = $excel.Workbooks.Open($item.path, 0, $true)
            $sheet = $workbook.Worksheets.Item('Employees')
            $cell = $sheet.Range($item.cell)
            $excel.CalculateFullRebuild()
            $record = @{
                name = [string]$item.name
                hasArray = [bool]$cell.HasArray
                value = [string]$cell.Text
                formula = [string]$cell.Formula
                formula2 = [string]$cell.Formula2
            }
            Write-Output ('RESULT:' + (ConvertTo-Json -Compress -InputObject $record))
        } finally {
            if ($cell -ne $null) {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($cell)
            }
            if ($sheet -ne $null) {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet)
            }
            if ($workbook -ne $null) {
                $workbook.Close($false) | Out-Null
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
            }
        }
    }
} finally {
    if ($excel -ne $null) {
        $excel.Quit() | Out-Null
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""


def _make_workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["salary", "region", "flag", "num"])
    rows = (
        (10, "WEST", "Y", 1),
        (10, "EAST", "N", 2),
        (10, "NORTH", "Y", 3),
        (10, "west", "N", 4),
        (10, "SOUTH", "Y", 5),
        (10, "=1/0", "Y", 6),
        (10, "EAST", "N", 7),
        (10, None, "N", 8),
        (10, None, "Y", 9),
        (10, "SOUTH", "N", "=1/0"),
    )
    for row_number, row in enumerate(rows, start=2):
        for column, value in enumerate(row, start=1):
            if value is not None:
                sheet.cell(row=row_number, column=column, value=value)
    workbook.save(path)
    return path.resolve()


def _typed_schema(schema: WorkbookSchema) -> WorkbookSchema:
    types = {
        "A": ColumnType.NUMERIC,
        "B": ColumnType.TEXT,
        "C": ColumnType.TEXT,
        "D": ColumnType.NUMERIC,
    }
    sheets = tuple(
        sheet.model_copy(
            update={
                "columns": tuple(
                    column.model_copy(
                        update={
                            "data_type": types.get(
                                column.column_letter.upper(), column.data_type
                            )
                        }
                    )
                    for column in sheet.columns
                )
            }
        )
        for sheet in schema.sheets
    )
    return schema.model_copy(update={"sheets": sheets})


def _field(letter: str, header: str) -> FieldRef:
    return FieldRef(key=f"{SHEET}!{letter}", sheet=SHEET, header=header)


def _condition(
    field: FieldRef,
    operator: ComparisonOperator,
    value: object = None,
    *,
    values: tuple[object, ...] = (),
    upper_value: object = None,
) -> Condition:
    return Condition(
        field=field,
        operator=operator,
        value=value,  # type: ignore[arg-type]
        values=values,  # type: ignore[arg-type]
        upper_value=upper_value,  # type: ignore[arg-type]
    )


def _nodes(
    *,
    conditions: tuple[Condition, ...] = (),
    tree: FilterGroup | None = None,
    function: AggregateFunction = AggregateFunction.SUM,
) -> list[object]:
    nodes: list[object] = [ScanNode(id="scan1", sheet=SHEET)]
    if tree is not None:
        nodes.append(FilterNode(id="filter1", condition_tree=tree))
    elif conditions:
        nodes.append(FilterNode(id="filter1", conditions=conditions))
    nodes.extend(
        (
            AggregateNode(
                id="aggregate1",
                function=function,
                field=_field("A", "salary"),
            ),
            EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="aggregate1"),
            WriteNode(
                id="write1",
                target_sheet=SHEET,
                target_cell="E2",
                content=WriteContent.FORMULA,
                source_node="emit1",
            ),
        )
    )
    return nodes


def _cases() -> tuple[tuple[str, list[object], int], ...]:
    region = _field("B", "region")
    num = _field("D", "num")
    west = _condition(region, ComparisonOperator.EQ, "West")
    east = _condition(region, ComparisonOperator.EQ, "East")
    return (
        (
            "or_sum",
            _nodes(tree=FilterGroup(operator="or", conditions=(west, east))),
            40,
        ),
        (
            "in_count",
            _nodes(
                conditions=(
                    _condition(
                        region,
                        ComparisonOperator.IN,
                        values=("West", "East", "South"),
                    ),
                ),
                function=AggregateFunction.COUNT,
            ),
            6,
        ),
        (
            "not_in_count",
            _nodes(
                conditions=(
                    _condition(
                        region,
                        ComparisonOperator.NOT_IN,
                        values=("West", "East"),
                    ),
                ),
                function=AggregateFunction.COUNT,
            ),
            5,
        ),
        (
            "negated_or_sum",
            _nodes(
                tree=FilterGroup(
                    operator="or",
                    conditions=(west, east),
                    negated=True,
                )
            ),
            60,
        ),
        (
            "between_count",
            _nodes(
                conditions=(
                    _condition(
                        num,
                        ComparisonOperator.BETWEEN,
                        2,
                        upper_value=9,
                    ),
                ),
                function=AggregateFunction.COUNT,
            ),
            8,
        ),
        (
            "neq_count",
            _nodes(
                conditions=(
                    _condition(region, ComparisonOperator.NEQ, "West"),
                ),
                function=AggregateFunction.COUNT,
            ),
            7,
        ),
        (
            "text_case_count",
            _nodes(
                conditions=(
                    _condition(region, ComparisonOperator.EQ, "west"),
                ),
                function=AggregateFunction.COUNT,
            ),
            2,
        ),
        (
            "error_cell_or_sum",
            _nodes(
                tree=FilterGroup(
                    operator="or",
                    conditions=(
                        _condition(region, ComparisonOperator.EQ, "South"),
                        _condition(num, ComparisonOperator.GT, 8),
                    ),
                )
            ),
            30,
        ),
    )


def _excel_results(
    tmp_path: Path, items: tuple[dict[str, str], ...]
) -> tuple[dict[str, Any], ...]:
    powershell = shutil.which("powershell")
    if sys.platform != "win32" or powershell is None:
        pytest.skip("Excel COM checks require Windows PowerShell")

    payload_path = tmp_path / "legacy_array_payload.json"
    script_path = tmp_path / "legacy_array_probe.ps1"
    payload_path.write_text(json.dumps({"items": list(items)}), encoding="utf-8")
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
            "Excel COM array-formula probe failed: "
            f"returncode={completed.returncode}\n{completed.stderr}"
        )
    results = tuple(
        json.loads(line.split(":", 1)[1])
        for line in completed.stdout.splitlines()
        if line.startswith("RESULT:")
    )
    assert len(results) == len(items)
    return results


def test_legacy_masks_are_correct_in_excel_formula_and_formula2_views(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _make_workbook(tmp_path / "legacy_mask.xlsx")
    schema = _typed_schema(load_workbook_schema(str(source)))
    legacy = config.model_copy(
        update={
            "formula": config.formula.model_copy(
                update={"compatibility": FormulaCompatibility.LEGACY}
            )
        }
    )

    expected: dict[str, int] = {}
    items: list[dict[str, str]] = []
    for name, nodes, value in _cases():
        plan = validate_plan(
            OperationPlan.from_nodes(nodes, query=f"legacy {name}"),  # type: ignore[arg-type]
            legacy,
            schema,
        )
        spec = generate_formula(plan, schema, legacy)
        assert spec is not None
        assert spec.requires_legacy_array_entry is True
        assert "SUMPRODUCT(" in spec.formula
        assert "IFERROR(" in spec.formula
        output = tmp_path / f"{name}_assistant.xlsx"
        audit = AuditEntry(
            query=name,
            plan_id=plan.plan_id,
            ast_hash=plan.plan_hash,
            source_path=str(source),
            formula=spec.formula,
            independent_value=IndependentValue(value=value),
        )
        write_execution_result(
            source,
            audit,
            config=legacy,
            formula=spec,
            value=IndependentValue(value=value),
            output_path=output,
        )
        expected[name] = value
        items.append(
            {"name": name, "path": str(output), "cell": "E2"}
        )

    results = _excel_results(tmp_path, tuple(items))
    assert {result["name"] for result in results} == set(expected)
    for result in results:
        name = result["name"]
        assert result["hasArray"] is True, name
        assert result["value"] == str(expected[name]), name
        for view in ("formula", "formula2"):
            assert result[view].startswith("=SUMPRODUCT("), (name, view)
            assert "IFERROR(" in result[view], (name, view)
