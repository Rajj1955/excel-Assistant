"""Workbook contract tests: headers, identity, reliability."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from excel_assistant.enums import Severity
from excel_assistant.schemas.workbook import (
    EXCEL_MAX_ROW,
    ColumnMeta,
    ColumnType,
    HeaderConfig,
    HeaderMode,
    SchemaWarning,
    SheetMeta,
    WorkbookSchema,
)

pytestmark = pytest.mark.unit


def make_column(
    sheet: str = "Employees",
    letter: str = "C",
    header: str = "Salary",
    index: int = 2,
    **overrides: object,
) -> ColumnMeta:
    payload: dict[str, object] = {
        "key": f"{sheet}!{letter}",
        "sheet": sheet,
        "column_letter": letter,
        "index": index,
        "header_path": (header,) if header else (),
        "header_original": header,
        "header_normalized": header.lower(),
        "data_type": ColumnType.NUMERIC,
    }
    payload.update(overrides)
    return ColumnMeta.model_validate(payload)


def make_schema(columns: tuple[ColumnMeta, ...], **overrides: object) -> WorkbookSchema:
    sheet = SheetMeta(
        name="Employees",
        index=0,
        columns=columns,
        row_count=10,
        column_count=len(columns),
    )
    payload: dict[str, object] = {
        "workbook_id": "wb-001",
        "path": "hr.xlsx",
        "sheets": (sheet,),
    }
    payload.update(overrides)
    return WorkbookSchema.model_validate(payload)


def test_header_config_defaults_to_single_row() -> None:
    config = HeaderConfig()
    assert config.start_row == 1
    assert config.row_count == 1
    assert config.mode is HeaderMode.SINGLE

    with pytest.raises(ValidationError):
        HeaderConfig(start_row=0)


def test_header_config_multi_row_rules() -> None:
    with pytest.raises(ValidationError):
        HeaderConfig(row_count=2, mode=HeaderMode.SINGLE)
    with pytest.raises(ValidationError):
        HeaderConfig(row_count=1, mode=HeaderMode.MULTI_ROW_FLAT)

    config = HeaderConfig(row_count=2, mode=HeaderMode.MULTI_ROW_HIERARCHICAL)
    assert config.row_count == 2
    assert config.fill_forward_merged is True


def test_header_config_supports_up_to_twenty_rows() -> None:
    config = HeaderConfig(
        start_row=2,
        row_count=3,
        mode=HeaderMode.MULTI_ROW_HIERARCHICAL,
    )
    assert config.row_count == 3

    with pytest.raises(ValidationError):
        HeaderConfig(row_count=21, mode=HeaderMode.MULTI_ROW_FLAT)


def test_header_config_range_must_fit_the_worksheet_grid() -> None:
    with pytest.raises(ValidationError):
        HeaderConfig(start_row=EXCEL_MAX_ROW + 1)
    with pytest.raises(ValidationError):
        HeaderConfig(
            start_row=EXCEL_MAX_ROW,
            row_count=2,
            mode=HeaderMode.MULTI_ROW_FLAT,
        )

    last_row = HeaderConfig(start_row=EXCEL_MAX_ROW)
    assert last_row.start_row == EXCEL_MAX_ROW


def test_column_qualified_name_and_empty_header() -> None:
    column = make_column()
    assert column.qualified_name == "Employees.Salary"
    assert column.key == "Employees!C"

    empty = make_column(letter="D", header="", is_empty_header=True)
    assert empty.qualified_name == "Employees!D"
    assert empty.is_empty_header is True


def test_multi_row_header_path_is_preserved() -> None:
    column = make_column(
        letter="D",
        header="Q1 | Sales",
        header_path=("Q1", "Sales"),
        is_merged=True,
        fill_forward_applied=True,
    )
    assert column.header_path == ("Q1", "Sales")
    assert column.is_merged is True
    assert column.fill_forward_applied is True
    assert column.qualified_name == "Employees.Q1 | Sales"
    assert column.header_key == "q1|sales"


def test_header_key_is_never_column_identity() -> None:
    duplicate_a = make_column(letter="C", index=2, header="Sales")
    duplicate_b = make_column(letter="D", index=3, header="Sales")
    assert duplicate_a.header_key == duplicate_b.header_key == "sales"
    assert duplicate_a.key != duplicate_b.key

    empty = make_column(letter="E", index=4, header="", is_empty_header=True)
    assert empty.header_key == "_e"


def test_header_key_and_lookup_use_canonical_normalization() -> None:
    column = make_column(
        letter="F",
        index=5,
        header="Total Sales ($)",
        header_normalized="total sales",
    )
    assert column.header_key == "total sales"

    schema = make_schema((column,))
    assert schema.columns_by_header_key("Total Sales ($)") == (column,)
    assert schema.columns_by_header_key("total_sales") == (column,)
    assert schema.columns_by_header_key("total sales") == (column,)
    assert schema.columns_by_header_key("total") == ()

    hierarchical = make_column(
        letter="G",
        index=6,
        header="Sales | Q1",
        header_path=("Sales", "Q1"),
        header_normalized="sales | q1",
    )
    assert hierarchical.header_key == "sales|q1"
    assert make_schema((hierarchical,)).columns_by_header_key("Sales | Q1") == (
        hierarchical,
    )


def test_workbook_uniqueness_of_column_keys() -> None:
    first = make_column(letter="C", index=2)
    duplicate = make_column(letter="C", index=2)
    with pytest.raises(ValidationError):
        make_schema((first, duplicate))


def test_column_key_must_belong_to_sheet() -> None:
    column = make_column()
    with pytest.raises(ValidationError):
        WorkbookSchema(
            workbook_id="wb-001",
            path="hr.xlsx",
            sheets=(
                SheetMeta(name="Finance", index=0, columns=(column,)),
            ),
        )


def test_identity_includes_workbook_and_sheet_and_column() -> None:
    schema = make_schema((make_column(),))
    column = schema.column_by_key("Employees!C")
    assert column is not None
    assert schema.identity(column) == "wb-001:Employees!C"


def test_same_header_in_two_sheets_is_never_collapsed_to_one_match() -> None:
    employees = make_column(sheet="Employees", letter="C", header="Salary")
    contractors = make_column(sheet="Contractors", letter="C", header="Salary")
    schema = WorkbookSchema(
        workbook_id="wb-001",
        path="hr.xlsx",
        sheets=(
            SheetMeta(name="Employees", index=0, columns=(employees,)),
            SheetMeta(name="Contractors", index=1, columns=(contractors,)),
        ),
    )

    candidates = schema.columns_by_header_key("salary")
    assert len(candidates) == 2
    assert {column.key for column in candidates} == {
        "Employees!C",
        "Contractors!C",
    }
    assert {column.qualified_name for column in candidates} == {
        "Employees.Salary",
        "Contractors.Salary",
    }
    assert schema.columns_by_header_key("missing") == ()


def test_lookup_helpers() -> None:
    schema = make_schema((make_column(),))
    assert schema.sheet("employees") is not None
    assert schema.sheet("missing") is None
    assert [column.key for column in schema.iter_columns()] == ["Employees!C"]
    assert schema.sheets[0].column_by_letter("c") is not None
    assert schema.sheets[0].columns_by_normalized("Salary") == (make_column(),)
    assert schema.sheets[0].columns_by_normalized("missing") == ()


def test_unreliable_schema_carries_warnings() -> None:
    warning = SchemaWarning(
        code="header-ambiguous",
        message="Header row could not be determined reliably",
        severity=Severity.WARNING,
        sheet="Employees",
    )
    schema = make_schema(
        (make_column(),),
        schema_warnings=(warning,),
        is_reliable=False,
    )
    assert schema.is_reliable is False
    assert schema.schema_warnings[0].severity is Severity.WARNING
    assert schema.as_debug_dict()["is_reliable"] is False


def test_unreliable_sheet_forces_workbook_unreliable() -> None:
    sheet = SheetMeta(
        name="Employees",
        index=0,
        columns=(make_column(),),
        row_count=10,
        column_count=1,
        is_reliable=False,
    )
    with pytest.raises(ValidationError):
        WorkbookSchema(
            workbook_id="wb-001",
            path="hr.xlsx",
            sheets=(sheet,),
            is_reliable=True,
        )

    schema = WorkbookSchema(
        workbook_id="wb-001",
        path="hr.xlsx",
        sheets=(sheet,),
        is_reliable=False,
    )
    assert schema.is_reliable is False


def test_json_round_trip() -> None:
    schema = make_schema((make_column(),))
    payload = schema.model_dump(mode="json")
    restored = WorkbookSchema.model_validate(payload)
    assert restored.workbook_id == schema.workbook_id
    assert restored.sheets[0].columns[0].qualified_name == "Employees.Salary"
