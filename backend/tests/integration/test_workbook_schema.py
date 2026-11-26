"""Integration tests for real-workbook schema extraction."""

from __future__ import annotations

import hashlib
import json
import zipfile
from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant.cli import main
from excel_assistant.errors import (
    CorruptWorkbookError,
    PasswordProtectedWorkbookError,
    UnsupportedWorkbookFormatError,
    WorkbookError,
    WorkbookNotFoundError,
    WorkbookStructureError,
)
from excel_assistant.schemas.workbook import (
    ColumnType,
    HeaderConfig,
    HeaderMode,
)
from excel_assistant.workbook import load_workbook_schema, open_workbook_source
from excel_assistant.workbook.extraction import extract_workbook_schema
from excel_assistant.workbook.source import WorkbookSource

pytestmark = pytest.mark.integration


def save_workbook(workbook: Workbook, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    workbook.close()
    return path


def warning_codes(sheet_or_schema: object) -> set[str]:
    warnings = getattr(sheet_or_schema, "warnings", None)
    if warnings is None:
        warnings = getattr(sheet_or_schema, "schema_warnings", ())
    return {warning.code for warning in warnings}


def test_single_header_schema_and_types(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Employees"
    worksheet.append(["Employee ID", "Name", "Salary", "Start Date", "Active"])
    worksheet.append([1, "Alice", 50_000.5, date(2020, 1, 15), True])
    worksheet.append([2, "Bob", 60_000, date(2021, 5, 1), False])
    path = save_workbook(workbook, tmp_path / "employees.xlsx")

    schema = load_workbook_schema(str(path))

    assert schema.path == str(path.resolve())
    assert schema.workbook_hash == hashlib.sha256(path.read_bytes()).hexdigest()
    assert schema.workbook_id.startswith("wb_")
    assert len(schema.workbook_id) == len("wb_") + 32
    assert schema.is_reliable is True
    assert schema.header_config == HeaderConfig()
    assert schema.schema_warnings == ()

    sheet = schema.sheets[0]
    assert sheet.name == "Employees"
    assert sheet.row_count == 2
    assert sheet.column_count == 5
    assert sheet.is_reliable is True
    assert sheet.warnings == ()
    assert [column.key for column in sheet.columns] == [
        "Employees!A",
        "Employees!B",
        "Employees!C",
        "Employees!D",
        "Employees!E",
    ]
    assert [column.index for column in sheet.columns] == [0, 1, 2, 3, 4]

    employee_id, name, salary, start_date, active = sheet.columns
    assert employee_id.qualified_name == "Employees.Employee ID"
    assert employee_id.header_normalized == "employee id"
    assert employee_id.data_type is ColumnType.NUMERIC
    assert employee_id.samples == (1, 2)
    assert name.data_type is ColumnType.TEXT
    assert name.samples == ("Alice", "Bob")
    assert salary.data_type is ColumnType.NUMERIC
    assert start_date.data_type is ColumnType.DATE
    assert active.data_type is ColumnType.BOOLEAN
    assert schema.identity(employee_id) == f"{schema.workbook_id}:Employees!A"


def test_multi_row_hierarchical_merged_header(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Employees"
    worksheet["A1"] = "Employee"
    worksheet.merge_cells("A1:A2")
    worksheet["B1"] = "Sales"
    worksheet.merge_cells("B1:C1")
    worksheet["B2"] = "Q1"
    worksheet["C2"] = "Q2"
    worksheet["D1"] = "Salary"
    worksheet.append([])
    worksheet["A3"] = "Alice"
    worksheet["B3"] = 10
    worksheet["C3"] = 20
    worksheet["D3"] = 50_000
    worksheet["A4"] = "Bob"
    worksheet["B4"] = 30
    worksheet["C4"] = 40
    worksheet["D4"] = 60_000
    path = save_workbook(workbook, tmp_path / "hierarchical.xlsx")

    config = HeaderConfig(
        start_row=1,
        row_count=2,
        mode=HeaderMode.MULTI_ROW_HIERARCHICAL,
    )
    schema = load_workbook_schema(str(path), header_config=config)
    sheet = schema.sheets[0]
    by_letter = {column.column_letter: column for column in sheet.columns}

    assert by_letter["A"].header_path == ("Employee",)
    assert by_letter["A"].header_original == "Employee"
    assert by_letter["A"].is_merged is True
    assert by_letter["A"].fill_forward_applied is True

    assert by_letter["B"].header_path == ("Sales", "Q1")
    assert by_letter["B"].header_original == "Sales | Q1"
    assert by_letter["B"].is_merged is True
    assert by_letter["B"].fill_forward_applied is False

    assert by_letter["C"].header_path == ("Sales", "Q2")
    assert by_letter["C"].header_original == "Sales | Q2"
    assert by_letter["C"].header_normalized == "sales | q2"
    assert by_letter["C"].is_merged is True
    assert by_letter["C"].fill_forward_applied is True

    assert sheet.row_count == 2
    assert len(schema.columns_by_header_key("sales|q2")) == 1


def test_repeated_non_merged_header_levels_are_preserved(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Repeated"
    worksheet["A1"] = "Sales"
    worksheet["A2"] = "Sales"
    worksheet["B1"] = "Region"
    worksheet["B2"] = "Name"
    worksheet["A3"] = 10
    worksheet["B3"] = "North"
    path = save_workbook(workbook, tmp_path / "repeated.xlsx")

    schema = load_workbook_schema(
        str(path),
        header_config=HeaderConfig(
            row_count=2,
            mode=HeaderMode.MULTI_ROW_HIERARCHICAL,
        ),
    )
    sheet = schema.sheets[0]
    by_letter = {column.column_letter: column for column in sheet.columns}

    assert by_letter["A"].header_path == ("Sales", "Sales")
    assert by_letter["A"].header_original == "Sales | Sales"
    assert by_letter["A"].header_key == "sales|sales"
    assert by_letter["A"].fill_forward_applied is False
    assert by_letter["B"].header_path == ("Region", "Name")
    assert schema.is_reliable is True


def test_merge_metadata_distinguishes_fill_forward_from_repeated_text(
    tmp_path: Path,
) -> None:
    """Regression: collapse only when Excel merge metadata proves a duplicate.

    Case 1 has an actual vertical merge: ``A2`` is a ``MergedCell`` and the
    anchor value is filled forward. Case 2 has two independently populated
    ``Cell`` objects that happen to contain the same text; both levels must
    survive.
    """

    merged_workbook = Workbook()
    merged_sheet = merged_workbook.active
    merged_sheet.title = "Merged"
    merged_sheet["A1"] = "Employee"
    merged_sheet.merge_cells("A1:A2")
    merged_sheet["B1"] = "Region"
    merged_sheet["B2"] = "Name"
    merged_sheet["A3"] = "Alice"
    merged_sheet["B3"] = "North"

    assert [str(cell_range) for cell_range in merged_sheet.merged_cells.ranges] == [
        "A1:A2"
    ]
    assert merged_sheet["A1"].value == "Employee"
    assert merged_sheet["A2"].value is None
    assert type(merged_sheet["A2"]).__name__ == "MergedCell"
    merged_path = save_workbook(merged_workbook, tmp_path / "merged_regression.xlsx")

    merged_schema = load_workbook_schema(
        str(merged_path),
        header_config=HeaderConfig(
            row_count=2,
            mode=HeaderMode.MULTI_ROW_HIERARCHICAL,
        ),
    )
    merged_sheet_meta = merged_schema.sheets[0]
    merged_by_letter = {
        column.column_letter: column for column in merged_sheet_meta.columns
    }

    assert merged_by_letter["A"].header_path == ("Employee",)
    assert merged_by_letter["A"].header_original == "Employee"
    assert merged_by_letter["A"].header_key == "employee"
    assert merged_by_letter["A"].is_merged is True
    assert merged_by_letter["A"].fill_forward_applied is True
    assert merged_by_letter["B"].header_path == ("Region", "Name")
    assert merged_by_letter["B"].is_merged is False
    assert merged_by_letter["B"].fill_forward_applied is False

    repeated_workbook = Workbook()
    repeated_sheet = repeated_workbook.active
    repeated_sheet.title = "Repeated"
    repeated_sheet["A1"] = "Sales"
    repeated_sheet["A2"] = "Sales"
    repeated_sheet["B1"] = "Region"
    repeated_sheet["B2"] = "Name"
    repeated_sheet["A3"] = 10
    repeated_sheet["B3"] = "North"

    assert list(repeated_sheet.merged_cells.ranges) == []
    assert repeated_sheet["A1"].value == "Sales"
    assert repeated_sheet["A2"].value == "Sales"
    assert type(repeated_sheet["A2"]).__name__ == "Cell"
    repeated_path = save_workbook(
        repeated_workbook, tmp_path / "repeated_regression.xlsx"
    )

    repeated_schema = load_workbook_schema(
        str(repeated_path),
        header_config=HeaderConfig(
            row_count=2,
            mode=HeaderMode.MULTI_ROW_HIERARCHICAL,
        ),
    )
    repeated_sheet_meta = repeated_schema.sheets[0]
    repeated_by_letter = {
        column.column_letter: column for column in repeated_sheet_meta.columns
    }

    assert repeated_by_letter["A"].header_path == ("Sales", "Sales")
    assert repeated_by_letter["A"].header_original == "Sales | Sales"
    assert repeated_by_letter["A"].header_key == "sales|sales"
    assert repeated_by_letter["A"].is_merged is False
    assert repeated_by_letter["A"].fill_forward_applied is False
    assert len(repeated_schema.columns_by_header_key("sales|sales")) == 1
    assert repeated_schema.columns_by_header_key("sales") == ()
    assert repeated_by_letter["B"].header_path == ("Region", "Name")


def test_multi_row_flat_header_joins_lines_with_space(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Totals"
    worksheet["A1"] = "Total"
    worksheet["A2"] = "Salary"
    worksheet["B1"] = "Total"
    worksheet["B2"] = "Bonus"
    worksheet["A3"] = 100
    worksheet["B3"] = 10
    path = save_workbook(workbook, tmp_path / "flat.xlsx")

    schema = load_workbook_schema(
        str(path),
        header_config=HeaderConfig(
            row_count=2,
            mode=HeaderMode.MULTI_ROW_FLAT,
        ),
    )
    sheet = schema.sheets[0]

    assert sheet.columns[0].header_path == ("Total Salary",)
    assert sheet.columns[0].header_original == "Total Salary"
    assert sheet.columns[0].header_normalized == "total salary"
    assert sheet.columns[0].header_key == "total salary"
    assert sheet.row_count == 1
    assert schema.is_reliable is True


def test_empty_header_and_duplicate_headers_are_preserved(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "People"
    worksheet["A1"] = "Name"
    worksheet["C1"] = "Name"
    worksheet["D1"] = "Salary"
    worksheet["A2"] = "Alice"
    worksheet["B2"] = "unheadered"
    worksheet["C2"] = "Alicia"
    worksheet["D2"] = 10
    worksheet["A3"] = "Bob"
    worksheet["C3"] = "Bobby"
    worksheet["D3"] = 20
    path = save_workbook(workbook, tmp_path / "duplicates.xlsx")

    schema = load_workbook_schema(str(path))
    sheet = schema.sheets[0]
    by_letter = {column.column_letter: column for column in sheet.columns}

    assert set(by_letter) == {"A", "B", "C", "D"}
    assert by_letter["B"].is_empty_header is True
    assert by_letter["B"].header_path == ()
    assert by_letter["B"].header_original == ""
    assert by_letter["B"].data_type is ColumnType.TEXT
    assert by_letter["B"].samples == ("unheadered",)

    assert {"empty-header", "duplicate-header"} <= warning_codes(sheet)
    assert schema.is_reliable is True
    assert len(schema.columns_by_header_key("name")) == 2
    assert {column.column_letter for column in schema.columns_by_header_key("name")} == {
        "A",
        "C",
    }


def test_blank_rows_and_blank_columns_are_reported(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet["A1"] = "Name"
    worksheet["B1"] = "Salary"
    worksheet["D1"] = "Dept"
    worksheet["A2"] = "Alice"
    worksheet["B2"] = 10
    worksheet["D2"] = "IT"
    worksheet["A3"] = "Bob"
    worksheet["B3"] = 20
    worksheet["D3"] = "HR"
    worksheet["A5"] = "Carol"
    worksheet["B5"] = 30
    worksheet["D5"] = "Ops"
    path = save_workbook(workbook, tmp_path / "gaps.xlsx")

    schema = load_workbook_schema(str(path))
    sheet = schema.sheets[0]

    assert sheet.row_count == 4
    assert sheet.column_count == 3
    assert [column.column_letter for column in sheet.columns] == ["A", "B", "D"]
    assert {"blank-data-rows", "blank-columns-skipped"} <= warning_codes(sheet)
    assert "4" in next(
        warning.message
        for warning in sheet.warnings
        if warning.code == "blank-data-rows"
    )
    assert "C" in next(
        warning.message
        for warning in sheet.warnings
        if warning.code == "blank-columns-skipped"
    )
    assert schema.is_reliable is True


def test_mixed_data_types_are_unknown_and_warned(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Mixed"
    worksheet["A1"] = "Value"
    worksheet["A2"] = 1
    worksheet["A3"] = "two"
    worksheet["A4"] = 3
    path = save_workbook(workbook, tmp_path / "mixed.xlsx")

    schema = load_workbook_schema(str(path))
    sheet = schema.sheets[0]

    assert sheet.columns[0].data_type is ColumnType.UNKNOWN
    assert "mixed-data-types" in warning_codes(sheet)
    assert schema.is_reliable is True


def test_excel_error_values_are_preserved_but_do_not_set_column_type(
    tmp_path: Path,
) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Errors"
    worksheet["A1"] = "Value"
    worksheet["A2"] = "#DIV/0!"
    worksheet["A3"] = 4
    worksheet["B1"] = "OnlyErrors"
    worksheet["B2"] = "#N/A"
    path = save_workbook(workbook, tmp_path / "errors.xlsx")

    schema = load_workbook_schema(str(path))
    sheet = schema.sheets[0]
    by_letter = {column.column_letter: column for column in sheet.columns}

    assert by_letter["A"].data_type is ColumnType.NUMERIC
    assert by_letter["A"].samples == ("#DIV/0!", 4)
    assert by_letter["B"].data_type is ColumnType.UNKNOWN
    assert "excel-error-values" in warning_codes(sheet)
    assert "mixed-data-types" not in warning_codes(sheet)
    assert "unknown-data-type" not in warning_codes(sheet)
    assert schema.is_reliable is True
    error_warning = next(
        warning for warning in sheet.warnings if warning.code == "excel-error-values"
    )
    assert "excluded from type inference" in error_warning.message
    assert "never as text or zero" in error_warning.message
    assert "A, B" in error_warning.message


def test_preamble_before_configured_header_row(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Report"
    worksheet["A1"] = "Monthly Report"
    worksheet["A3"] = "Name"
    worksheet["B3"] = "Salary"
    worksheet["A4"] = "Alice"
    worksheet["B4"] = 10
    path = save_workbook(workbook, tmp_path / "preamble.xlsx")

    schema = load_workbook_schema(
        str(path),
        header_config=HeaderConfig(start_row=3),
    )
    sheet = schema.sheets[0]

    assert sheet.header_config.start_row == 3
    assert sheet.row_count == 1
    assert [column.header_original for column in sheet.columns] == ["Name", "Salary"]
    assert "data-above-header" in warning_codes(sheet)
    assert schema.is_reliable is True


def test_header_range_outside_sheet_is_unreliable(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Outside"
    worksheet["A1"] = "Data"
    worksheet["B1"] = 1
    path = save_workbook(workbook, tmp_path / "outside.xlsx")

    schema = load_workbook_schema(
        str(path),
        header_config=HeaderConfig(
            start_row=3,
            row_count=2,
            mode=HeaderMode.MULTI_ROW_FLAT,
        ),
    )
    sheet = schema.sheets[0]

    assert schema.is_reliable is False
    assert sheet.is_reliable is False
    assert sheet.columns == ()
    assert "header-range-outside-sheet" in warning_codes(sheet)


def test_empty_sheet_is_reliable_with_an_informational_warning(
    tmp_path: Path,
) -> None:
    workbook = Workbook()
    workbook.active.title = "Empty"
    path = save_workbook(workbook, tmp_path / "empty.xlsx")

    schema = load_workbook_schema(str(path))
    sheet = schema.sheets[0]

    assert schema.is_reliable is True
    assert sheet.row_count == 0
    assert sheet.column_count == 0
    assert sheet.columns == ()
    assert warning_codes(sheet) == {"empty-sheet"}


def test_uncached_formula_values_are_not_coerced_to_zero(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Formulas"
    worksheet["A1"] = "Value"
    worksheet["A2"] = "=1+1"
    worksheet["A3"] = 3
    path = save_workbook(workbook, tmp_path / "formula.xlsx")

    schema = load_workbook_schema(str(path))
    column = schema.sheets[0].columns[0]

    assert column.data_type is ColumnType.UNKNOWN
    assert column.samples == (3,)
    assert "uncached-formula-values" in warning_codes(schema.sheets[0])
    assert schema.is_reliable is True


def test_cached_formula_values_are_used_for_headers_and_types() -> None:
    formula_workbook = Workbook()
    formula_sheet = formula_workbook.active
    formula_sheet.title = "Formulas"
    formula_sheet["A1"] = "=HEADER_TEXT()"
    formula_sheet["B1"] = "=HEADER_WITHOUT_CACHE()"
    formula_sheet["A2"] = "=1+1"
    formula_sheet["B2"] = "=2+2"

    value_workbook = Workbook()
    value_sheet = value_workbook.active
    value_sheet.title = "Formulas"
    value_sheet["A1"] = "Name"
    value_sheet["B1"] = None
    value_sheet["A2"] = 2
    value_sheet["B2"] = 4

    source = WorkbookSource(
        path=Path("synthetic-cached-formulas.xlsx"),
        sha256="a" * 64,
        size_bytes=128,
        extension=".xlsx",
        is_macro_enabled=False,
        workbook_formulas=formula_workbook,
        workbook_values=value_workbook,
    )
    try:
        schema = extract_workbook_schema(source)
    finally:
        value_workbook.close()
        formula_workbook.close()

    sheet = schema.sheets[0]
    by_letter = {column.column_letter: column for column in sheet.columns}

    assert by_letter["A"].header_original == "Name"
    assert by_letter["A"].data_type is ColumnType.NUMERIC
    assert by_letter["A"].samples == (2,)
    assert by_letter["B"].is_empty_header is True
    assert by_letter["B"].data_type is ColumnType.NUMERIC
    assert by_letter["B"].samples == (4,)
    assert "uncached-header-formula" in warning_codes(sheet)
    assert "uncached-formula-values" not in warning_codes(sheet)
    assert schema.is_reliable is True


def test_data_without_headers_is_unreliable_but_structurally_preserved(
    tmp_path: Path,
) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "NoHeaders"
    worksheet["A2"] = "Alice"
    worksheet["B2"] = 10
    path = save_workbook(workbook, tmp_path / "no_headers.xlsx")

    schema = load_workbook_schema(str(path))
    sheet = schema.sheets[0]

    assert schema.is_reliable is False
    assert sheet.is_reliable is False
    assert [column.key for column in sheet.columns] == ["NoHeaders!A", "NoHeaders!B"]
    assert all(column.is_empty_header for column in sheet.columns)
    assert "no-header-detected" in warning_codes(sheet)


def test_per_sheet_header_configuration_and_unknown_sheet_error(
    tmp_path: Path,
) -> None:
    workbook = Workbook()
    first = workbook.active
    first.title = "First"
    first["A1"] = "Name"
    first["A2"] = "Alice"
    second = workbook.create_sheet("Second")
    second["A1"] = "Report"
    second["A3"] = "Name"
    second["A4"] = "Bob"
    path = save_workbook(workbook, tmp_path / "per_sheet.xlsx")

    schema = load_workbook_schema(
        str(path),
        sheet_header_configs={
            "Second": HeaderConfig(start_row=3),
        },
    )
    assert schema.sheets[0].header_config.start_row == 1
    assert schema.sheets[0].row_count == 1
    assert schema.sheets[1].header_config.start_row == 3
    assert schema.sheets[1].row_count == 1

    with pytest.raises(WorkbookStructureError):
        load_workbook_schema(
            str(path),
            sheet_header_configs={"Missing": HeaderConfig()},
        )
    with pytest.raises(WorkbookStructureError):
        load_workbook_schema(
            str(path),
            sheet_header_configs={
                "First": HeaderConfig(),
                "first": HeaderConfig(start_row=2),
            },
        )


def test_disabling_merged_header_fill_forward_is_explicit(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Merged"
    worksheet["A1"] = "Employee"
    worksheet["B1"] = "Sales"
    worksheet.merge_cells("B1:C1")
    worksheet["B2"] = "Q1"
    worksheet["C2"] = "Q2"
    worksheet["A3"] = "Alice"
    worksheet["B3"] = 1
    worksheet["C3"] = 2
    path = save_workbook(workbook, tmp_path / "no_fill.xlsx")

    schema = load_workbook_schema(
        str(path),
        header_config=HeaderConfig(
            row_count=2,
            mode=HeaderMode.MULTI_ROW_HIERARCHICAL,
            fill_forward_merged=False,
        ),
    )
    sheet = schema.sheets[0]
    by_letter = {column.column_letter: column for column in sheet.columns}

    assert by_letter["B"].header_path == ("Sales", "Q1")
    assert by_letter["C"].header_path == ("Q2",)
    assert by_letter["C"].is_merged is True
    assert by_letter["C"].fill_forward_applied is False
    assert "merged-header-fill-disabled" in warning_codes(sheet)
    assert schema.is_reliable is True


def test_merged_anchor_above_header_with_fill_disabled_is_explained(
    tmp_path: Path,
) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "AnchorAbove"
    worksheet["A1"] = "Employee"
    worksheet.merge_cells("A1:A2")
    worksheet["B2"] = "Salary"
    worksheet["A3"] = "Alice"
    worksheet["B3"] = 100
    path = save_workbook(workbook, tmp_path / "anchor_above.xlsx")

    schema = load_workbook_schema(
        str(path),
        header_config=HeaderConfig(start_row=2, fill_forward_merged=False),
    )
    sheet = schema.sheets[0]
    by_letter = {column.column_letter: column for column in sheet.columns}

    assert by_letter["A"].header_path == ()
    assert by_letter["A"].is_merged is True
    assert by_letter["A"].fill_forward_applied is False
    assert by_letter["B"].header_path == ("Salary",)
    message = next(
        warning.message
        for warning in sheet.warnings
        if warning.code == "merged-header-fill-disabled"
    )
    assert "anchor outside the configured header rows" in message
    assert schema.is_reliable is True


def test_xlsm_is_accepted_and_xls_is_rejected(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Macro"
    worksheet["A1"] = "Name"
    worksheet["A2"] = "Alice"
    xlsm = save_workbook(workbook, tmp_path / "macro.xlsm")

    schema = load_workbook_schema(str(xlsm))
    assert schema.sheets[0].columns[0].header_original == "Name"

    with open_workbook_source(xlsm) as source:
        assert source.extension == ".xlsm"
        assert source.is_macro_enabled is True
        assert source.workbook_id.startswith("wb_")

    (tmp_path / "legacy.xls").write_bytes(b"legacy placeholder")
    with pytest.raises(UnsupportedWorkbookFormatError):
        load_workbook_schema(str(tmp_path / "legacy.xls"))
    (tmp_path / "binary.xlsb").write_bytes(b"binary placeholder")
    with pytest.raises(UnsupportedWorkbookFormatError):
        load_workbook_schema(str(tmp_path / "binary.xlsb"))


def test_corrupt_password_protected_and_missing_files(tmp_path: Path) -> None:
    corrupt = tmp_path / "corrupt.xlsx"
    corrupt.write_bytes(b"this is not a zip package")
    with pytest.raises(CorruptWorkbookError) as corrupt_error:
        load_workbook_schema(str(corrupt))
    assert corrupt_error.value.code == "corrupt_workbook"

    protected = tmp_path / "protected.xlsx"
    protected.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
    with pytest.raises(PasswordProtectedWorkbookError) as protected_error:
        load_workbook_schema(str(protected))
    assert protected_error.value.code == "password_protected_workbook"

    incomplete = tmp_path / "incomplete.xlsx"
    with zipfile.ZipFile(incomplete, "w") as archive:
        archive.writestr("not_excel.txt", "hello")
    with pytest.raises(CorruptWorkbookError):
        load_workbook_schema(str(incomplete))

    empty = tmp_path / "empty.xlsx"
    empty.write_bytes(b"")
    with pytest.raises(CorruptWorkbookError) as empty_error:
        load_workbook_schema(str(empty))
    assert empty_error.value.details["size_bytes"] == 0

    directory = tmp_path / "directory.xlsx"
    directory.mkdir()
    with pytest.raises(WorkbookError) as directory_error:
        load_workbook_schema(str(directory))
    assert directory_error.value.code == "workbook_error"

    with pytest.raises(WorkbookNotFoundError) as missing_error:
        load_workbook_schema(str(tmp_path / "missing.xlsx"))
    assert missing_error.value.code == "workbook_not_found"


def test_hidden_worksheets_are_included_with_a_warning(tmp_path: Path) -> None:
    workbook = Workbook()
    visible = workbook.active
    visible.title = "Visible"
    visible["A1"] = "Name"
    visible["A2"] = "Alice"
    hidden = workbook.create_sheet("Hidden")
    hidden["A1"] = "Code"
    hidden["A2"] = 1
    hidden.sheet_state = "hidden"
    path = save_workbook(workbook, tmp_path / "hidden.xlsx")

    schema = load_workbook_schema(str(path))

    assert [sheet.name for sheet in schema.sheets] == ["Visible", "Hidden"]
    assert warning_codes(schema.sheets[0]) == set()
    assert "hidden-sheet" in warning_codes(schema.sheets[1])
    assert schema.is_reliable is True


def test_unreadable_chart_sheet_is_a_typed_structure_error(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet["A1"] = "Name"
    worksheet["A2"] = "Alice"
    workbook.create_chartsheet("Chart")
    path = save_workbook(workbook, tmp_path / "chart_sheet.xlsx")

    with pytest.raises(WorkbookStructureError) as excinfo:
        load_workbook_schema(str(path))
    assert "chart sheet" in excinfo.value.message.lower()


def test_loadable_chart_sheet_is_skipped_with_an_informational_warning(
    tmp_path: Path,
) -> None:
    from openpyxl.chart import BarChart

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet["A1"] = "Name"
    worksheet["A2"] = "Alice"
    chart_sheet = workbook.create_chartsheet("Chart")
    chart_sheet.add_chart(BarChart())
    path = save_workbook(workbook, tmp_path / "chart_with_drawing.xlsx")

    schema = load_workbook_schema(str(path))

    assert [sheet.name for sheet in schema.sheets] == ["Data"]
    assert schema.is_reliable is True
    assert warning_codes(schema) == {"chart-sheet-skipped"}
    message = schema.schema_warnings[0].message
    assert "Chart" in message


def test_schema_extraction_never_modifies_the_source_workbook(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Protected"
    worksheet["A1"] = "Name"
    worksheet["A2"] = "Alice"
    path = save_workbook(workbook, tmp_path / "untouched.xlsx")
    before = path.read_bytes()

    schema = load_workbook_schema(str(path))

    assert schema.sheets[0].columns[0].header_original == "Name"
    assert path.read_bytes() == before


def test_content_hash_is_stable_across_rename_and_changes_with_content(
    tmp_path: Path,
) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet["A1"] = "Name"
    worksheet["A2"] = "Alice"
    first_path = save_workbook(workbook, tmp_path / "first.xlsx")
    second_path = tmp_path / "renamed.xlsx"
    second_path.write_bytes(first_path.read_bytes())

    first = load_workbook_schema(str(first_path))
    second = load_workbook_schema(str(second_path))
    assert first.workbook_hash == second.workbook_hash
    assert first.workbook_id == second.workbook_id
    assert first.path != second.path

    reopened = load_workbook(first_path)
    reopened["Data"]["A2"] = "Bob"
    save_workbook(reopened, first_path)
    changed = load_workbook_schema(str(first_path))
    assert changed.workbook_hash != first.workbook_hash
    assert changed.workbook_id != first.workbook_id


def test_same_header_in_two_sheets_is_never_collapsed(tmp_path: Path) -> None:
    workbook = Workbook()
    employees = workbook.active
    employees.title = "Employees"
    employees["A1"] = "Salary"
    employees["A2"] = 100
    contractors = workbook.create_sheet("Contractors")
    contractors["A1"] = "Salary"
    contractors["A2"] = 200
    path = save_workbook(workbook, tmp_path / "two_sheets.xlsx")

    schema = load_workbook_schema(str(path))
    candidates = schema.columns_by_header_key("salary")

    assert len(candidates) == 2
    assert {column.key for column in candidates} == {"Employees!A", "Contractors!A"}
    assert {column.qualified_name for column in candidates} == {
        "Employees.Salary",
        "Contractors.Salary",
    }
    assert len({schema.identity(column) for column in candidates}) == 2


def test_sample_limit_is_respected(tmp_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Samples"
    worksheet["A1"] = "Value"
    for row in range(2, 8):
        worksheet.cell(row=row, column=1, value=row)
    path = save_workbook(workbook, tmp_path / "samples.xlsx")

    schema = load_workbook_schema(str(path), sample_limit=2)
    assert schema.sheets[0].columns[0].samples == (2, 3)


def test_cli_schema_command(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Cli"
    worksheet["A1"] = "Name"
    worksheet["A2"] = "Alice"
    path = save_workbook(workbook, tmp_path / "cli.xlsx")

    assert main(["schema", str(path), "--header-start", "1", "--header-rows", "1"]) == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["sheets"][0]["name"] == "Cli"
    assert payload["sheets"][0]["columns"][0]["header_original"] == "Name"

    assert main(["schema", str(path), "--header-rows", "2"]) == 2
    error_payload = json.loads(capsys.readouterr().out)
    assert error_payload["code"] == "validation_error"

    assert main(["schema", str(path), "--sample-limit", "0"]) == 2
    sample_payload = json.loads(capsys.readouterr().out)
    assert sample_payload == {
        "code": "validation_error",
        "message": "sample_limit must be at least 1",
    }
