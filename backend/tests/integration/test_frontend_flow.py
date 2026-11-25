"""Integration tests for the Step 9 frontend helper layer."""

from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from frontend.service import (
    formula_display,
    output_attachment,
    prepare_workbook,
    response_json,
    run_assistant,
    schema_columns,
    table_records,
    value_display,
)
from excel_assistant.config import AppConfig, OrchestrationConfig
from excel_assistant.schemas.api import ResponseStatus

pytestmark = pytest.mark.integration


def _static_config(config: AppConfig) -> AppConfig:
    return config.model_copy(
        update={"orchestration": OrchestrationConfig(semantic_enabled=False)}
    )


def _workbook(tmp_path: Path, name: str = "book.xlsx") -> Path:
    path = tmp_path / name
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Employees"
    worksheet.append(["salary", "region"])
    worksheet.append([100, "West"])
    worksheet.append([70, "East"])
    worksheet.append([50, "West"])
    workbook.save(path)
    workbook.close()
    return path


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_frontend_helper_runs_a_real_aggregate_query(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    source_hash = _sha256(source)

    response = run_assistant(
        "sum salary",
        source,
        write_policy="copy_only",
        session_id="ui-1",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    assert value_display(response) == "220"
    formula = formula_display(response)
    assert formula is not None
    assert "SUM" in formula

    attachment = output_attachment(response)
    assert attachment is not None
    assert attachment.filename.endswith("_assistant.xlsx")
    assert attachment.data
    assert _sha256(source) == source_hash
    json.loads(response_json(response))


def test_frontend_helper_runs_a_real_sorted_table_query(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_assistant(
        "sort employees by salary descending",
        source,
        write_policy="copy_only",
        session_id="ui-2",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    assert table_records(response) == [
        {"salary": 100, "region": "West"},
        {"salary": 70, "region": "East"},
        {"salary": 50, "region": "West"},
    ]
    assert output_attachment(response) is not None


def test_frontend_helper_surfaces_a_planning_rejection(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    source_hash = _sha256(source)

    response = run_assistant(
        "sum salary sorted by region",
        source,
        write_policy="copy_only",
        session_id="ui-3",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "planning_rejected"
    assert response.data["plan_rejection"] == "invalid-plan"
    assert "execution" not in response.data
    assert output_attachment(response) is None
    assert _sha256(source) == source_hash
    assert not (tmp_path / "book_assistant.xlsx").exists()
    json.loads(response_json(response))


def test_frontend_helper_returns_schema_metadata(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_assistant(
        "what columns are in this workbook",
        source,
        write_policy="copy_only",
        session_id="ui-4",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    columns = schema_columns(response)
    headers = {column["header"] for column in columns}
    assert {"salary", "region"} <= headers
    assert response.data["workbook_schema"]["sheets"]


def test_frontend_helper_keeps_the_local_original_under_backup_policy(
    tmp_path: Path, config: AppConfig
) -> None:
    local_original = _workbook(tmp_path)
    original_hash = _sha256(local_original)
    workspace = tmp_path / "workspace"
    uploaded_copy = prepare_workbook(
        local_original.read_bytes(),
        local_original.name,
        workspace,
    )
    copy_hash = _sha256(uploaded_copy)

    response = run_assistant(
        "sum salary",
        uploaded_copy,
        write_policy="in_place_with_backup",
        session_id="ui-5",
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    assert _sha256(local_original) == original_hash
    assert _sha256(uploaded_copy) != copy_hash

    backups = list(workspace.glob("*.bak"))
    assert len(backups) == 1
    assert _sha256(backups[0]) == copy_hash

    attachment = output_attachment(response)
    assert attachment is not None
    assert attachment.filename == uploaded_copy.name
    assert attachment.data == uploaded_copy.read_bytes()
