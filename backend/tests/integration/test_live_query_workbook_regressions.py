"""End-to-end regressions for the four live business queries.

The fixture mirrors the multi-sheet shape used by the browser smoke workbook:
employees have a department/location/salary, and sales have a month/location/
revenue. No query-specific alias is configured; all binding comes from the
workbook's sampled values and the explicit aggregate/sort field anchor.
"""

from __future__ import annotations

import hashlib
import sys
from datetime import date
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from frontend.service import output_attachment, run_assistant
from excel_assistant.config import AppConfig, OrchestrationConfig
from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import ResponseStatus

pytestmark = pytest.mark.integration

_EMPLOYEES = [
    (101, "Aarav Sharma", "IT", "Bangalore", 72000, date(2022, 4, 11), 4.5),
    (102, "Diya Patel", "HR", "Mumbai", 54000, date(2021, 8, 2), 4.1),
    (103, "Kabir Verma", "IT", "Bangalore", 85000, date(2020, 1, 15), 4.8),
    (104, "Meera Nair", "Finance", "Chennai", 68000, date(2023, 3, 20), 4.2),
    (105, "Ishaan Gupta", "IT", "Pune", 61000, date(2022, 11, 7), 3.9),
    (106, "Ananya Rao", "HR", "Bangalore", 58000, date(2024, 2, 1), 4.4),
    (107, "Rohan Das", "Finance", "Mumbai", 76000, date(2019, 6, 17), 4.6),
    (108, "Sara Khan", "IT", "Hyderabad", 79000, date(2021, 9, 13), 4.3),
    (109, "Vivaan Joshi", "Sales", "Bangalore", 64000, date(2023, 7, 24), 4.0),
    (110, "Ira Menon", "Sales", "Chennai", 59000, date(2022, 5, 9), 3.9),
    (111, "Aditya Roy", "Finance", "Bangalore", 82000, date(2020, 10, 5), 4.7),
    (112, "Tara Singh", "IT", "Mumbai", 67000, date(2024, 1, 8), 3.8),
]

_SALES = [
    ("January", "Bangalore", "A", 100000),
    ("January", "Bangalore", "B", 97000),
    ("February", "Bangalore", "A", 50000),
    ("January", "Mumbai", "A", 120000),
]


def _static_config(config: AppConfig) -> AppConfig:
    return config.model_copy(
        update={"orchestration": OrchestrationConfig(semantic_enabled=False)}
    )


def _workbook(tmp_path: Path) -> Path:
    path = tmp_path / "business.xlsx"
    workbook = Workbook()
    employees = workbook.active
    employees.title = "Employees"
    employees.append(
        [
            "Employee ID",
            "Name",
            "Department",
            "Location",
            "Salary",
            "Joining Date",
            "Performance Rating",
        ]
    )
    for row in _EMPLOYEES:
        employees.append(list(row))

    sales = workbook.create_sheet("Sales")
    sales.append(["Month", "Location", "Product", "Revenue"])
    for row in _SALES:
        sales.append(list(row))

    workbook.save(path)
    workbook.close()
    return path


def _ambiguous_value_workbook(tmp_path: Path) -> Path:
    path = tmp_path / "ambiguous.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Employees"
    worksheet.append(["Name", "Department", "Team", "Salary"])
    worksheet.append(["A", "IT", "IT", 100])
    worksheet.append(["B", "HR", "Sales", 200])
    workbook.save(path)
    workbook.close()
    return path


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _attachment_rows(attachment: object, sheet_name: str) -> list[tuple[object, ...]]:
    data = attachment.data  # type: ignore[attr-defined]
    workbook = load_workbook(BytesIO(data), data_only=True)
    try:
        worksheet = workbook[sheet_name]
        return [
            tuple(cell.value for cell in row)
            for row in worksheet.iter_rows(min_row=2)
        ]
    finally:
        workbook.close()


def _results_value(attachment: object) -> str | None:
    data = attachment.data  # type: ignore[attr-defined]
    workbook = load_workbook(BytesIO(data), data_only=True)
    try:
        worksheet = workbook["Assistant Results"]
        return worksheet.cell(row=2, column=10).value
    finally:
        workbook.close()


@pytest.mark.parametrize(
    ("query", "expected"),
    [
        ("Calculate the average salary of employees in the IT department.", 72800.0),
        ("average salary of employees in IT", 72800.0),
        ("Calculate total revenue for Bangalore in January.", 197000.0),
        ("sum revenue for Bangalore in January", 197000.0),
        (
            "sum revenue in the Sales sheet where Location is Bangalore "
            "and Month is January",
            197000.0,
        ),
    ],
)
def test_live_aggregate_queries_bind_values_without_guessing(
    tmp_path: Path,
    config: AppConfig,
    query: str,
    expected: float,
) -> None:
    source = _workbook(tmp_path)
    source_hash = _sha256(source)

    response = run_query(
        query,
        source,
        write_policy="copy_only",
        config=_static_config(config),
        session_id="live-aggregate",
    )

    assert response.status is ResponseStatus.OK
    assert response.data["execution"]["value"]["value"] == expected
    attachment = output_attachment(response)
    assert attachment is not None
    assert _results_value(attachment) == str(expected)
    assert _sha256(source) == source_hash


@pytest.mark.parametrize(
    ("query", "names", "salaries"),
    [
        (
            "Show employees in Bangalore sorted by salary in descending order.",
            ["Kabir Verma", "Aditya Roy", "Aarav Sharma", "Vivaan Joshi", "Ananya Rao"],
            [85000, 82000, 72000, 64000, 58000],
        ),
        (
            "Show employees in Bangalore ordered by Salary descending",
            ["Kabir Verma", "Aditya Roy", "Aarav Sharma", "Vivaan Joshi", "Ananya Rao"],
            [85000, 82000, 72000, 64000, 58000],
        ),
        (
            "Show the five employees with the highest salary.",
            ["Kabir Verma", "Aditya Roy", "Sara Khan", "Rohan Das", "Aarav Sharma"],
            [85000, 82000, 79000, 76000, 72000],
        ),
        (
            "Show the top five employees by salary",
            ["Kabir Verma", "Aditya Roy", "Sara Khan", "Rohan Das", "Aarav Sharma"],
            [85000, 82000, 79000, 76000, 72000],
        ),
        (
            "Show ten employees with the highest salary",
            [
                "Kabir Verma",
                "Aditya Roy",
                "Sara Khan",
                "Rohan Das",
                "Aarav Sharma",
                "Meera Nair",
                "Tara Singh",
                "Vivaan Joshi",
                "Ishaan Gupta",
                "Ira Menon",
            ],
            [85000, 82000, 79000, 76000, 72000, 68000, 67000, 64000, 61000, 59000],
        ),
    ],
)
def test_live_sorted_queries_return_expected_rows_and_download(
    tmp_path: Path,
    config: AppConfig,
    query: str,
    names: list[str],
    salaries: list[int],
) -> None:
    source = _workbook(tmp_path)
    active_config = _static_config(config)

    response = run_assistant(
        query,
        source,
        write_policy="copy_only",
        config=active_config,
        session_id="live-sorted",
    )

    assert response.status is ResponseStatus.OK
    execution = response.data["execution"]
    rows = execution["table"]["rows"]
    assert [row[1] for row in rows] == names
    assert [row[4] for row in rows] == salaries

    attachment = output_attachment(response)
    assert attachment is not None
    written = _attachment_rows(attachment, active_config.write.table_sheet_name)
    assert [row[1] for row in written] == names
    assert [row[4] for row in written] == salaries


def test_bare_superlative_still_returns_one_row(
    tmp_path: Path, config: AppConfig
) -> None:
    response = run_query(
        "employee with the highest salary",
        _workbook(tmp_path),
        write_policy="copy_only",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    rows = response.data["execution"]["table"]["rows"]
    assert [row[1] for row in rows] == ["Kabir Verma"]


def test_unmatched_value_is_rejected_instead_of_guessed(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    source_hash = _sha256(source)

    response = run_query(
        "average salary of employees in Paris",
        source,
        write_policy="copy_only",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "planning_rejected"
    assert response.data["plan_rejection"] == "unresolved-field"
    assert output_attachment(response) is None
    assert _sha256(source) == source_hash


def test_multi_candidate_value_binding_is_rejected_instead_of_guessed(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _ambiguous_value_workbook(tmp_path)
    source_hash = _sha256(source)

    response = run_query(
        "average salary of employees in IT",
        source,
        write_policy="copy_only",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "planning_rejected"
    assert response.data["plan_rejection"] == "ambiguous-field"
    assert output_attachment(response) is None
    assert _sha256(source) == source_hash


def test_ambiguous_explicit_field_is_still_rejected(
    tmp_path: Path, config: AppConfig
) -> None:
    response = run_query(
        "sum revenue where location is Bangalore",
        _workbook(tmp_path),
        write_policy="copy_only",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "planning_rejected"
    assert response.data["plan_rejection"] == "ambiguous-field"


def test_unanchored_value_only_filter_still_clarifies(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    source_hash = _sha256(source)

    response = run_query(
        "show employees in IT",
        source,
        write_policy="copy_only",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert "execution" not in response.data
    assert output_attachment(response) is None
    assert _sha256(source) == source_hash
