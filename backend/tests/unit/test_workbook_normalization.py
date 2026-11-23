"""Header normalization and path assembly tests."""

from __future__ import annotations

from datetime import date, datetime, time
from decimal import Decimal

import pytest

from excel_assistant.schemas.workbook import HeaderMode
from excel_assistant.workbook.headers import assemble_header_path, header_texts
from excel_assistant.workbook.normalization import (
    canonical_header_key,
    cell_text,
    collapse_whitespace,
    display_header_path,
    normalize_header,
    normalize_header_path,
)

pytestmark = pytest.mark.unit


def test_normalize_header_is_stable_and_keeps_words() -> None:
    assert normalize_header("  Total   Sales ($) ") == "total sales"
    assert normalize_header("Q1_Sales") == "q1 sales"
    assert normalize_header("No. of Items") == "no of items"
    assert normalize_header("Café") == "café"
    assert normalize_header("R&D") == "r d"
    assert normalize_header("   ") == ""


def test_cell_text_renders_excel_values() -> None:
    assert cell_text(None) == ""
    assert cell_text("  Alice  ") == "Alice"
    assert cell_text(True) == "TRUE"
    assert cell_text(False) == "FALSE"
    assert cell_text(2024.0) == "2024"
    assert cell_text(2024.5) == "2024.5"
    assert cell_text(Decimal("2.50")) == "2.5"
    assert cell_text(date(2024, 1, 31)) == "2024-01-31"
    assert cell_text(datetime(2024, 1, 31, 10, 30)) == "2024-01-31 10:30:00"
    assert cell_text(time(10, 30)) == "10:30:00"


def test_collapse_whitespace_handles_non_breaking_spaces() -> None:
    assert collapse_whitespace("  A\u00a0 B \n C ") == "A B C"


def test_header_paths_preserve_hierarchy_and_collapse_vertical_merges() -> None:
    assert assemble_header_path(("Employee", "Employee"), HeaderMode.MULTI_ROW_HIERARCHICAL) == (
        "Employee",
    )
    assert assemble_header_path(
        ("Employee", "Employee"),
        HeaderMode.MULTI_ROW_HIERARCHICAL,
        fill_forward_flags=(False, True),
    ) == ("Employee",)
    assert assemble_header_path(
        ("Sales", "Sales"),
        HeaderMode.MULTI_ROW_HIERARCHICAL,
        fill_forward_flags=(False, False),
    ) == ("Sales", "Sales")
    assert assemble_header_path(
        ("Employee", "Q1"),
        HeaderMode.MULTI_ROW_HIERARCHICAL,
        fill_forward_flags=(True, False),
    ) == ("Employee", "Q1")
    assert assemble_header_path(("Sales", "Q1"), HeaderMode.MULTI_ROW_HIERARCHICAL) == (
        "Sales",
        "Q1",
    )
    assert assemble_header_path(("Sales", "Q1"), HeaderMode.MULTI_ROW_FLAT) == (
        "Sales Q1",
    )
    assert assemble_header_path(("Salary",), HeaderMode.SINGLE) == ("Salary",)
    assert assemble_header_path(("", "  "), HeaderMode.MULTI_ROW_HIERARCHICAL) == ()


def test_header_path_flags_must_align_with_values() -> None:
    with pytest.raises(ValueError):
        assemble_header_path(
            ("Sales", "Q1"),
            HeaderMode.MULTI_ROW_HIERARCHICAL,
            fill_forward_flags=(False,),
        )


def test_header_texts_and_display_path() -> None:
    assert display_header_path(("Sales", "Q1")) == "Sales | Q1"
    assert normalize_header_path(("Sales", "Q1")) == "sales | q1"
    assert header_texts(("Sales", "Q1")) == ("Sales | Q1", "sales | q1")
    assert header_texts(()) == ("", "")


def test_canonical_header_key_accepts_display_name_path_and_key_forms() -> None:
    assert canonical_header_key("Sales | Q1") == "sales|q1"
    assert canonical_header_key("sales | q1") == "sales|q1"
    assert canonical_header_key("sales|q1") == "sales|q1"
    assert canonical_header_key("  Total   Sales ($) ") == "total sales"
    assert canonical_header_key("") == ""
    assert canonical_header_key("Q1_Sales") == "q1 sales"
