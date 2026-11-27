"""Cross-module checks for legacy array-formula execution.

The unit tests cover flag generation and writer storage. This module drives a
validated plan through the real executor and verifies that the resulting
workbook carries the CSE-style array formula only for the legacy mask profile.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_assistant.config import AppConfig
from excel_assistant.enums import FormulaCompatibility
from excel_assistant.execution.executor import execute_validated_plan_detailed
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.nlu import AggregateFunction, ComparisonOperator
from excel_assistant.schemas.workbook import ColumnType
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
from excel_assistant.workbook import load_workbook_schema
from excel_assistant.workbook.source import open_workbook_source

pytestmark = pytest.mark.integration

SHEET = "Employees"


def _make_workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["salary", "region"])
    regions = (
        "WEST",
        "EAST",
        "NORTH",
        "west",
        "SOUTH",
        "=1/0",
        "EAST",
        None,
        None,
        "SOUTH",
    )
    for row, region in enumerate(regions, start=2):
        sheet.cell(row=row, column=1, value=10)
        if region is None:
            continue
        sheet.cell(row=row, column=2, value=region)
    workbook.save(path)
    return path.resolve()


def _typed_schema(schema: object) -> object:
    sheets = tuple(
        sheet.model_copy(
            update={
                "columns": tuple(
                    column.model_copy(
                        update={
                            "data_type": {
                                "A": ColumnType.NUMERIC,
                                "B": ColumnType.TEXT,
                            }.get(column.column_letter.upper(), column.data_type)
                        }
                    )
                    for column in sheet.columns
                )
            }
        )
        for sheet in schema.sheets  # type: ignore[attr-defined]
    )
    return schema.model_copy(update={"sheets": sheets})  # type: ignore[attr-defined]


def _field(letter: str, header: str) -> FieldRef:
    return FieldRef(key=f"{SHEET}!{letter}", sheet=SHEET, header=header)


def _condition(value: str) -> Condition:
    return Condition(
        field=_field("B", "region"),
        operator=ComparisonOperator.EQ,
        value=value,
    )


def _validated_mask_plan(config: AppConfig, schema: object) -> object:
    nodes = (
        ScanNode(id="scan1", sheet=SHEET),
        FilterNode(
            id="filter1",
            condition_tree=FilterGroup(
                operator="or",
                conditions=(_condition("West"), _condition("East")),
            ),
        ),
        AggregateNode(
            id="aggregate1",
            function=AggregateFunction.SUM,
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
    return validate_plan(
        OperationPlan.from_nodes(list(nodes), query="legacy OR mask"),  # type: ignore[arg-type]
        config,
        schema,  # type: ignore[arg-type]
    )


@pytest.mark.parametrize(
    ("profile", "expects_array_formula"),
    (
        (FormulaCompatibility.LEGACY, True),
        (FormulaCompatibility.MODERN, False),
    ),
)
def test_executor_storage_matches_formula_compatibility_profile(
    profile: FormulaCompatibility,
    expects_array_formula: bool,
    config: AppConfig,
    tmp_path: Path,
) -> None:
    source_path = _make_workbook(tmp_path / "mask.xlsx")
    before = source_path.read_bytes()
    schema = _typed_schema(load_workbook_schema(str(source_path)))
    profile_config = config.model_copy(
        update={
            "formula": config.formula.model_copy(update={"compatibility": profile})
        }
    )
    plan = _validated_mask_plan(profile_config, schema)

    with open_workbook_source(source_path) as source:
        bundle = execute_validated_plan_detailed(
            plan, source, schema, profile_config
        )

    assert bundle.result.status.value == "ok"
    assert bundle.validation is not None
    assert bundle.validation.passed is True
    assert bundle.result.value is not None
    assert bundle.result.value.value == 40
    formula = bundle.result.formula
    assert formula is not None
    assert "SUMPRODUCT(" in formula.formula
    assert "IFERROR(" in formula.formula
    assert formula.compatibility is profile
    assert formula.requires_legacy_array_entry is expects_array_formula

    assert source_path.read_bytes() == before
    assert bundle.result.output_path is not None
    written = load_workbook(bundle.result.output_path, data_only=False)
    try:
        cell = written[SHEET]["E2"]
        if expects_array_formula:
            assert isinstance(cell.value, ArrayFormula)
            assert cell.value.ref == "E2"
            assert cell.value.text == formula.formula
        else:
            assert cell.value == formula.formula
    finally:
        written.close()
