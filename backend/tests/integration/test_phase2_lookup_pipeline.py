"""Checkpoint 4: real end-to-end Phase 2 lookup pipeline tests."""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

import excel_assistant.pipeline as pipeline
from excel_assistant.config import AppConfig, OrchestrationConfig, PhaseConfig
from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import ResponseStatus
from excel_assistant.schemas.confidence import ModelPrediction
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.workbook import ColumnType
from excel_assistant.workbook import load_workbook_schema as real_load_workbook_schema

pytestmark = pytest.mark.integration

BACKEND_ROOT = Path(__file__).resolve().parents[2]
_OFFLINE_VARS = {
    "HF_HUB_OFFLINE",
    "TRANSFORMERS_OFFLINE",
    "HF_HUB_DISABLE_TELEMETRY",
    "HF_HUB_DISABLE_IMPLICIT_TOKEN",
    "TOKENIZERS_PARALLELISM",
}
_VLOOKUP_QUERY = "vlookup salary for employee 101 by employee id in Employees"
_CROSS_SHEET_VLOOKUP_QUERY = (
    "vlookup salary for employee 101 by employee id on lookup source sheet "
    "Payroll in context sheet Employees"
)


class _RecordingPredictor:
    """Advisory predictor that records whether the pipeline consulted it."""

    def __init__(self, prediction: ModelPrediction) -> None:
        self.prediction = prediction
        self.calls: list[str] = []

    def predict(self, query: str) -> ModelPrediction:
        self.calls.append(query)
        return self.prediction


def _config(config: AppConfig, *, phase: int, semantic: bool = False) -> AppConfig:
    return config.model_copy(
        update={
            "phase": PhaseConfig(current_phase=phase),
            "orchestration": OrchestrationConfig(semantic_enabled=semantic),
        }
    )


def _workbook(
    tmp_path: Path,
    name: str,
    rows: tuple[tuple[object, object, object], ...] | None = None,
) -> Path:
    path = tmp_path / name
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["employee id", "salary", "department"])
    data = rows or (
        (101, 100, "Sales"),
        (102, 90, "West"),
        (103, 70, "Sales"),
        (104, 50, "Ops"),
    )
    for row in data:
        sheet.append(list(row))
    workbook.save(path)
    workbook.close()
    return path


def _cross_sheet_workbook(
    tmp_path: Path,
    name: str,
    rows: tuple[tuple[object, object], ...] | None = None,
    *,
    include_uncached: bool = False,
) -> Path:
    path = tmp_path / name
    workbook = Workbook()
    context = workbook.active
    context.title = "Employees"
    context.append(["employee id", "region"])
    context.append([101, "Sales"])
    context.append([102, "West"])
    source = workbook.create_sheet("Payroll")
    source.append(["employee id", "salary", "audit"])
    data = rows or ((101, 100), (102, 90), (103, 70), (104, 50))
    for row in data:
        source.append(list(row))
    if include_uncached:
        source["C2"] = "=1+1"
    workbook.save(path)
    workbook.close()
    return path


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _assert_typed_execution_error(response: Any, code: str) -> None:
    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    errors = list(response.error.details["errors"])
    assert errors[0].startswith(f"{code}:")
    execution = response.data["execution"]
    assert execution["status"] == "failed"
    assert any(item.startswith(f"{code}:") for item in execution["errors"])
    assert execution.get("value") is None


@pytest.mark.parametrize(
    ("method", "query", "expected_call", "expected_functions"),
    [
        (
            "vlookup",
            _VLOOKUP_QUERY,
            "VLOOKUP(101,'Employees'!A2:B5,2,0)",
            ("VLOOKUP",),
        ),
        (
            "xlookup",
            "xlookup salary by employee id for 101 in Employees",
            "XLOOKUP(101,'Employees'!A2:A5,'Employees'!B2:B5,,0)",
            ("XLOOKUP",),
        ),
        (
            "index_match",
            "index match salary by employee id for 101 in Employees",
            "MATCH(101,'Employees'!A2:A5,0)",
            ("INDEX", "MATCH"),
        ),
    ],
)
def test_all_lookup_methods_execute_end_to_end(
    tmp_path: Path,
    config: AppConfig,
    method: str,
    query: str,
    expected_call: str,
    expected_functions: tuple[str, ...],
) -> None:
    source = _workbook(tmp_path, f"{method}.xlsx")
    source_hash = _sha256(source)

    response = run_query(
        query,
        source,
        config=_config(config, phase=2),
        session_id=f"lookup-{method}",
    )

    assert response.status is ResponseStatus.OK
    assert response.data["intent"] == "lookup"
    assert response.data["source"] == "rules"
    assert response.data["plan_id"]
    assert response.data["plan_hash"]

    execution = response.data["execution"]
    assert execution["status"] == "ok"
    assert execution["audit"]["ast_hash"] == response.data["plan_hash"]
    assert execution["audit"]["plan_id"] == response.data["plan_id"]
    assert execution["value"]["value"] == 100
    assert execution["value"]["is_nan"] is False
    assert execution["value"]["error"] is None
    assert execution["formula_written"] is False
    assert response.data["validation"]["passed"] is True
    assert response.data["fidelity"]["has_risks"] is False
    assert response.data["source_integrity"]["has_uncached"] is False

    formula = execution["formula"]["formula"]
    assert expected_call in formula
    for function in expected_functions:
        assert function in execution["formula"]["functions_used"]
    assert formula.count("SUMPRODUCT(") == 2
    assert "#VALUE!" in formula
    assert "NA()" in formula
    assert '=""' in formula

    assert _sha256(source) == source_hash
    assert Path(execution["output_path"]).exists()
    json.dumps(response.model_dump(mode="json"), allow_nan=False)


@pytest.mark.parametrize(
    ("method", "query", "expected_call", "expected_functions"),
    [
        (
            "vlookup",
            _CROSS_SHEET_VLOOKUP_QUERY,
            "VLOOKUP(101,'Payroll'!A2:B5,2,0)",
            ("VLOOKUP",),
        ),
        (
            "xlookup",
            "xlookup salary by employee id for 101 on lookup source sheet "
            "Payroll in context sheet Employees",
            "XLOOKUP(101,'Payroll'!A2:A5,'Payroll'!B2:B5,,0)",
            ("XLOOKUP",),
        ),
        (
            "index_match",
            "index match salary by employee id for 101 on lookup source sheet "
            "Payroll in context sheet Employees",
            "MATCH(101,'Payroll'!A2:A5,0)",
            ("INDEX", "MATCH"),
        ),
    ],
)
def test_cross_sheet_lookup_executes_end_to_end(
    tmp_path: Path,
    config: AppConfig,
    method: str,
    query: str,
    expected_call: str,
    expected_functions: tuple[str, ...],
) -> None:
    source = _cross_sheet_workbook(tmp_path, f"cross-{method}.xlsx")
    source_hash = _sha256(source)

    response = run_query(
        query,
        source,
        config=_config(config, phase=2),
        session_id=f"cross-lookup-{method}",
    )

    assert response.status is ResponseStatus.OK
    assert response.data["intent"] == "lookup"
    assert response.data["source"] == "rules"
    assert response.data["validation"]["passed"] is True
    execution = response.data["execution"]
    assert execution["status"] == "ok"
    assert execution["value"]["value"] == 100
    assert execution["formula_written"] is False
    formula = execution["formula"]["formula"]
    assert expected_call in formula
    for function in expected_functions:
        assert function in execution["formula"]["functions_used"]
    assert formula.count("SUMPRODUCT(") == 2
    assert _sha256(source) == source_hash
    assert Path(execution["output_path"]).exists()
    json.dumps(response.model_dump(mode="json"), allow_nan=False)


@pytest.mark.parametrize(
    ("rows", "query", "code"),
    [
        (
            ((101, 100), (101, 200)),
            _CROSS_SHEET_VLOOKUP_QUERY,
            "lookup-ambiguous",
        ),
        (
            ((101, 100),),
            "vlookup salary for 999 by employee id on lookup source sheet "
            "Payroll in context sheet Employees",
            "lookup-no-match",
        ),
    ],
)
def test_cross_sheet_duplicate_and_no_match_errors_propagate(
    tmp_path: Path,
    config: AppConfig,
    rows: tuple[tuple[object, object], ...],
    query: str,
    code: str,
) -> None:
    source = _cross_sheet_workbook(tmp_path, f"cross-{code}.xlsx", rows)

    response = run_query(query, source, config=_config(config, phase=2))

    _assert_typed_execution_error(response, code)


def test_cross_sheet_blank_and_error_returns_are_preserved(
    tmp_path: Path,
    config: AppConfig,
) -> None:
    source = _cross_sheet_workbook(
        tmp_path,
        "cross-special.xlsx",
        ((101, None), (102, "#DIV/0!"), (103, 80)),
    )

    blank = run_query(
        "xlookup salary by employee id for 101 on lookup source sheet Payroll "
        "in context sheet Employees",
        source,
        config=_config(config, phase=2),
    )
    errored = run_query(
        "xlookup salary by employee id for 102 on lookup source sheet Payroll "
        "in context sheet Employees",
        source,
        config=_config(config, phase=2),
    )

    assert blank.status is ResponseStatus.OK
    assert blank.data["execution"]["value"]["is_nan"] is True
    assert errored.status is ResponseStatus.ERROR
    assert errored.data["validation"]["independent_value"]["error"] == "#DIV/0!"


def test_uncached_formula_on_secondary_sheet_is_disclosed(
    tmp_path: Path,
    config: AppConfig,
) -> None:
    source = _cross_sheet_workbook(
        tmp_path, "cross-uncached.xlsx", include_uncached=True
    )

    response = run_query(
        _CROSS_SHEET_VLOOKUP_QUERY,
        source,
        config=_config(config, phase=2),
    )

    assert response.status is ResponseStatus.OK
    assert response.data["execution"]["value"]["value"] == 100
    integrity = response.data["source_integrity"]
    assert integrity["has_uncached"] is True
    cells = integrity["uncached_formula_cells"]
    assert any(
        cell["sheet"].casefold() == "payroll" and cell["cell"] == "C2"
        for cell in cells
    )


def test_phase_one_rejects_lookup_before_workbook_access(
    tmp_path: Path,
    config: AppConfig,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _workbook(tmp_path, "phase-one.xlsx")
    source_hash = _sha256(source)

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("Phase 1 lookup must not reach the workbook layer")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(_VLOOKUP_QUERY, source, config=_config(config, phase=1))

    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.operation == "lookup"
    assert response.unsupported.required_phase == 2
    assert "current phase is 1" in response.unsupported.message
    assert "execution" not in response.data
    assert _sha256(source) == source_hash
    assert not (tmp_path / "phase-one_assistant.xlsx").exists()


def test_phase_two_requires_explicit_activation(
    tmp_path: Path,
    config: AppConfig,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("EXCEL_ASSISTANT_PHASE", raising=False)
    assert config.phase.current_phase == 1
    source = _workbook(tmp_path, "activation.xlsx")

    blocked = run_query(_VLOOKUP_QUERY, source, config=config)
    enabled = run_query(
        _VLOOKUP_QUERY, source, config=_config(config, phase=2)
    )

    assert blocked.status is ResponseStatus.UNSUPPORTED
    assert enabled.status is ResponseStatus.OK
    assert enabled.data["execution"]["value"]["value"] == 100


@pytest.mark.parametrize(
    ("query", "warning_prefix"),
    [
        (
            "look up salary in the Employees sheet",
            "missing-lookup-method:",
        ),
        (
            "vlookup salary by employee id in Employees",
            "missing-lookup-value:",
        ),
        (
            "vlookup salary and department for 101 by employee id in Employees",
            "ambiguous-lookup-evidence:",
        ),
    ],
)
def test_incomplete_lookup_evidence_clarifies_without_execution(
    tmp_path: Path,
    config: AppConfig,
    monkeypatch: pytest.MonkeyPatch,
    query: str,
    warning_prefix: str,
) -> None:
    source = _workbook(tmp_path, "incomplete.xlsx")
    source_hash = _sha256(source)

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("incomplete lookup evidence must not reach the workbook")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(query, source, config=_config(config, phase=2))

    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert any(warning.startswith(warning_prefix) for warning in response.warnings)
    assert "execution" not in response.data
    assert _sha256(source) == source_hash


@pytest.mark.parametrize(
    ("rows", "query", "code"),
    [
        (
            ((101, 100, "Sales"), (101, 200, "Ops")),
            _VLOOKUP_QUERY,
            "lookup-ambiguous",
        ),
        (None, "vlookup salary for 999 by employee id in Employees", "lookup-no-match"),
    ],
)
def test_duplicate_and_no_match_errors_propagate_through_run_query(
    tmp_path: Path,
    config: AppConfig,
    rows: tuple[tuple[object, object, object], ...] | None,
    query: str,
    code: str,
) -> None:
    source = _workbook(tmp_path, f"{code}.xlsx", rows)

    response = run_query(query, source, config=_config(config, phase=2))

    _assert_typed_execution_error(response, code)


def test_blank_lookup_return_is_explicitly_nan(
    tmp_path: Path,
    config: AppConfig,
) -> None:
    source = _workbook(
        tmp_path,
        "blank.xlsx",
        ((101, 100, "Sales"), (102, None, "West")),
    )

    response = run_query(
        "xlookup salary by employee id for 102 in Employees",
        source,
        config=_config(config, phase=2),
    )

    assert response.status is ResponseStatus.OK
    value = response.data["execution"]["value"]
    assert value["is_nan"] is True
    assert value["value"] is None
    assert value["error"] is None
    assert response.data["validation"]["passed"] is True
    assert any("NaN" in note for note in response.data["validation"]["notes"])


def test_error_return_cell_propagates_with_inferred_schema_type(
    tmp_path: Path,
    config: AppConfig,
) -> None:
    source = _workbook(
        tmp_path,
        "error-cell.xlsx",
        ((101, "#DIV/0!", "Sales"), (102, 50, "West")),
    )

    response = run_query(_VLOOKUP_QUERY, source, config=_config(config, phase=2))

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    assert response.data.get("plan_rejection") is None
    errors = list(response.error.details["errors"])
    assert "independent computation returned #DIV/0!" in errors
    validation = response.data["validation"]
    assert validation["passed"] is False
    assert validation["independent_value"]["error"] == "#DIV/0!"


def test_error_return_cell_propagates_when_schema_type_is_declared(
    tmp_path: Path,
    config: AppConfig,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _workbook(
        tmp_path,
        "typed-error-cell.xlsx",
        ((101, "#DIV/0!", "Sales"), (102, 50, "West")),
    )

    def typed_loader(*args: Any, **kwargs: Any) -> Any:
        schema = real_load_workbook_schema(*args, **kwargs)
        sheet = schema.sheets[0]
        columns = tuple(
            column.model_copy(update={"data_type": ColumnType.NUMERIC})
            if column.column_letter == "B"
            else column
            for column in sheet.columns
        )
        return schema.model_copy(
            update={"sheets": (sheet.model_copy(update={"columns": columns}),)}
        )

    monkeypatch.setattr(pipeline, "load_workbook_schema", typed_loader)

    response = run_query(_VLOOKUP_QUERY, source, config=_config(config, phase=2))

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    errors = list(response.error.details["errors"])
    assert "execution_error: formula validation did not pass" in errors
    assert any("#DIV/0!" in item for item in errors)
    validation = response.data["validation"]
    assert validation["passed"] is False
    assert validation["independent_value"]["error"] == "#DIV/0!"


def test_semantic_lookup_prediction_never_authorizes_execution(
    tmp_path: Path,
    config: AppConfig,
    make_prediction: Any,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _workbook(tmp_path, "semantic.xlsx")
    predictor = _RecordingPredictor(
        make_prediction(Intent.LOOKUP, calibrated=0.95, gap=0.6)
    )

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("semantic lookup proposal must not reach the workbook")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(
        "xyzzy request",
        source,
        config=_config(config, phase=2, semantic=True),
        predictor=predictor,
    )

    assert predictor.calls == ["xyzzy request"]
    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert response.data["kind"] == "missing_parameter"
    context = response.data["context"]
    assert context["intent"] == "lookup"
    assert context["source"] == "semantic"
    assert context["model_prediction"]["intent"] == "lookup"
    assert "execution" not in response.data


def test_phase_two_lookup_runs_without_network_access() -> None:
    code = """
import json
import socket
import tempfile
from pathlib import Path


def blocked(*args, **kwargs):
    raise RuntimeError("network access attempted")


socket.socket.connect = blocked
socket.socket.connect_ex = blocked
socket.create_connection = blocked
socket.getaddrinfo = blocked
socket.gethostbyname = blocked

from openpyxl import Workbook
from excel_assistant.pipeline import run_query

with tempfile.TemporaryDirectory() as folder:
    path = Path(folder) / "book.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["employee id", "salary"])
    sheet.append([101, 100])
    sheet.append([102, 90])
    workbook.save(path)
    workbook.close()
    response = run_query(
        "xlookup salary by employee id for 101 in Employees",
        path,
        session_id="offline-lookup",
    )
    print(json.dumps({
        "status": response.status.value,
        "value": response.data["execution"]["value"]["value"],
    }))
"""
    env = {key: value for key, value in os.environ.items() if key not in _OFFLINE_VARS}
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    env["PYTHONIOENCODING"] = "utf-8"
    env["EXCEL_ASSISTANT_PHASE"] = "2"
    env["EXCEL_ASSISTANT_SEMANTIC_ENABLED"] = "false"

    completed = subprocess.run(
        [sys.executable, "-B", "-c", code],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )

    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout.strip().splitlines()[-1])
    assert payload["status"] == "ok"
    assert payload["value"] == 100


def test_phase_two_cross_sheet_lookup_runs_without_network_access() -> None:
    code = """
import json
import socket
import tempfile
from pathlib import Path


def blocked(*args, **kwargs):
    raise RuntimeError("network access attempted")


socket.socket.connect = blocked
socket.socket.connect_ex = blocked
socket.create_connection = blocked
socket.getaddrinfo = blocked
socket.gethostbyname = blocked

from openpyxl import Workbook
from excel_assistant.pipeline import run_query

with tempfile.TemporaryDirectory() as folder:
    path = Path(folder) / "book.xlsx"
    workbook = Workbook()
    context = workbook.active
    context.title = "Employees"
    context.append(["employee id", "region"])
    context.append([101, "Sales"])
    source = workbook.create_sheet("Payroll")
    source.append(["employee id", "salary"])
    source.append([101, 100])
    workbook.save(path)
    workbook.close()
    response = run_query(
        "vlookup salary for 101 by employee id on lookup source sheet Payroll "
        "in context sheet Employees",
        path,
        session_id="offline-cross-sheet-lookup",
    )
    execution = response.data["execution"]
    print(json.dumps({
        "status": response.status.value,
        "value": execution["value"]["value"],
        "formula": execution["formula"]["formula"],
    }))
"""
    env = {key: value for key, value in os.environ.items() if key not in _OFFLINE_VARS}
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    env["PYTHONIOENCODING"] = "utf-8"
    env["EXCEL_ASSISTANT_PHASE"] = "2"
    env["EXCEL_ASSISTANT_SEMANTIC_ENABLED"] = "false"

    completed = subprocess.run(
        [sys.executable, "-B", "-c", code],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )

    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout.strip().splitlines()[-1])
    assert payload["status"] == "ok"
    assert payload["value"] == 100
    assert "'Payroll'!" in payload["formula"]
