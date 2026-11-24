"""End-to-end Step 8 pipeline tests using real stages and real workbooks."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook
from pydantic import ValidationError

from excel_assistant.config import AppConfig, OrchestrationConfig
from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import ResponseStatus
from excel_assistant.schemas.workbook import HeaderConfig
import excel_assistant.pipeline as pipeline

pytestmark = pytest.mark.integration


def _static_config(config: AppConfig) -> AppConfig:
    """Disable optional semantic artefacts; rules resolve every query here."""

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


def _mutated_bytes(tmp_path: Path, path: Path) -> bytes:
    modified = tmp_path / "modified.xlsx"
    workbook = load_workbook(path)
    workbook["Employees"]["C1"] = "note"
    workbook["Employees"]["C2"] = "changed after planning"
    workbook.save(modified)
    workbook.close()
    return modified.read_bytes()


def test_run_query_produces_ok_envelope_and_validated_artifact(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    source_hash = _sha256(source)

    response = run_query(
        "sum salary where region is West",
        source,
        config=_static_config(config),
        session_id="e2e-1",
    )

    assert response.status is ResponseStatus.OK
    assert response.session_id == "e2e-1"
    assert response.data["intent"] == "aggregate"
    assert response.data["workbook_hash"] == source_hash
    assert response.data["plan_hash"] == response.data["execution"]["audit"]["ast_hash"]
    assert response.data["execution"]["status"] == "ok"
    assert response.data["validation"]["passed"] is True
    assert response.data["fidelity"]["has_risks"] is False
    assert response.data["source_integrity"]["has_uncached"] is False

    execution = response.data["execution"]
    assert "SUMIFS" in execution["formula"]["formula"]
    assert execution["value"]["value"] == 150.0
    assert execution["formula_written"] is False
    assert execution["recalc_state"] is None

    output = Path(execution["output_path"])
    assert output.exists()
    assert _sha256(source) == source_hash

    written = load_workbook(output)
    try:
        results = written[config.write.results_sheet_name]
        assert results.cell(row=1, column=12).value == "workbook_hash"
        assert results.cell(row=2, column=12).value == source_hash
    finally:
        written.close()


def test_table_query_returns_rows_and_writes_a_table_sheet(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_query(
        "show employees where region is West",
        source,
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    execution = response.data["execution"]
    assert execution["formula"] is None
    assert execution["table"] is not None
    assert execution["table"]["columns"] == ["salary", "region"]
    assert execution["table"]["rows"] == [[100, "West"], [50, "West"]]
    assert execution["table"]["row_count"] == 2
    assert execution["value"]["value"] == 2

    output = Path(execution["output_path"])
    written = load_workbook(output, data_only=True)
    try:
        table = written[config.write.table_sheet_name]
        assert [cell.value for cell in table[1]] == ["salary", "region"]
        assert table["A2"].value == 100
        assert table["B2"].value == "West"
        assert table["A3"].value == 50
        assert table["B3"].value == "West"
    finally:
        written.close()


def test_schema_query_returns_actual_column_information(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_query(
        "what columns are in this workbook",
        source,
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    assert response.data["columns"] == [
        {
            "sheet": "Employees",
            "letter": "A",
            "key": "Employees!A",
            "header": "salary",
            "header_path": ["salary"],
            "type": "numeric",
            "is_empty_header": False,
        },
        {
            "sheet": "Employees",
            "letter": "B",
            "key": "Employees!B",
            "header": "region",
            "header_path": ["region"],
            "type": "text",
            "is_empty_header": False,
        },
    ]
    schema_payload = response.data["workbook_schema"]
    assert schema_payload["workbook_hash"] == _sha256(source)
    assert [
        column["header_original"] for column in schema_payload["sheets"][0]["columns"]
    ] == ["salary", "region"]
    response.model_dump(mode="json")


def test_sorted_table_query_returns_rows_in_requested_order(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_query(
        "sort employees by salary descending",
        source,
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    execution = response.data["execution"]
    assert execution["formula"] is None
    assert execution["table"]["columns"] == ["salary", "region"]
    assert execution["table"]["rows"] == [
        [100, "West"],
        [70, "East"],
        [50, "West"],
    ]

    output = Path(execution["output_path"])
    written = load_workbook(output, data_only=True)
    try:
        table = written[config.write.table_sheet_name]
        assert [cell.value for cell in table[2]] == [100, "West"]
        assert [cell.value for cell in table[3]] == [70, "East"]
        assert [cell.value for cell in table[4]] == [50, "West"]
    finally:
        written.close()


def test_filtered_sorted_table_query_returns_rows_in_requested_order(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_query(
        "show employees where region is West and salary > 40 "
        "sorted by salary descending",
        source,
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.OK
    execution = response.data["execution"]
    assert execution["table"]["columns"] == ["salary", "region"]
    assert execution["table"]["rows"] == [[100, "West"], [50, "West"]]
    assert execution["table"]["row_count"] == 2


def test_plain_aggregate_query_still_executes(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_query("sum salary", source, config=_static_config(config))

    assert response.status is ResponseStatus.OK
    assert response.data["execution"]["value"]["value"] == 220.0
    assert response.data["execution"]["table"] is None


def test_aggregate_with_resolved_sort_is_rejected_before_execution(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    source_hash = _sha256(source)

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("a rejected plan must not reach execution")

    monkeypatch.setattr(pipeline, "execute_validated_plan_detailed", forbidden)

    response = run_query(
        "sum salary sorted by region",
        source,
        config=_static_config(config),
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "planning_rejected"
    assert response.data["plan_status"] == "rejected"
    assert response.data["plan_rejection"] == "invalid-plan"
    assert "execution" not in response.data
    assert any("scalar" in reason for reason in response.data["plan_reasons"])
    json.dumps(response.model_dump(mode="json"), allow_nan=False)
    assert _sha256(source) == source_hash
    assert not (tmp_path / "book_assistant.xlsx").exists()


def test_clarification_does_not_load_a_workbook_or_write(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    source_hash = _sha256(source)

    def forbidden(*args: Any, **kwargs: Any) -> None:
        raise AssertionError("clarification must not reach the workbook layer")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(
        "do not sum salary", source, config=_static_config(config)
    )

    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert response.quick_replies
    assert "execution" not in response.data
    assert _sha256(source) == source_hash
    assert not (tmp_path / "book_assistant.xlsx").exists()


def test_unsupported_intent_does_not_load_a_workbook(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)

    def forbidden(*args: Any, **kwargs: Any) -> None:
        raise AssertionError("unsupported intent must not reach the workbook layer")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(
        "draw a chart of revenue", source, config=_static_config(config)
    )

    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.required_phase == 3
    assert "execution" not in response.data
    assert not (tmp_path / "book_assistant.xlsx").exists()


def test_planning_rejection_is_reported_without_execution(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_query(
        "write formula to sum salary", source, config=_static_config(config)
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "planning_rejected"
    assert response.data["plan_rejection"] == "missing-parameter"
    assert "execution" not in response.data
    assert not (tmp_path / "book_assistant.xlsx").exists()


def test_typed_workbook_error_becomes_an_error_envelope(
    tmp_path: Path, config: AppConfig
) -> None:
    response = run_query(
        "sum salary", tmp_path / "missing.xlsx", config=_static_config(config)
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "workbook_not_found"
    assert response.data == {}


def test_invalid_write_policy_is_a_typed_configuration_error(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)

    response = run_query(
        "sum salary",
        source,
        config=_static_config(config),
        write_policy="sometimes",
    )

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "configuration_error"
    assert response.error.details["write_policy"] == "sometimes"
    assert not (tmp_path / "book_assistant.xlsx").exists()


def test_pathological_query_returns_typed_error_envelope(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    query = "show employees where " + ("region is West and " * 500)

    response = run_query(query, source, config=_static_config(config))

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "query_too_complex"
    assert response.error.details["kind"] == "length"
    assert response.data == {}
    assert not (tmp_path / "book_assistant.xlsx").exists()


def test_recursion_error_is_contained_by_the_pipeline(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)

    def raise_recursion(*args: Any, **kwargs: Any) -> Any:
        raise RecursionError

    monkeypatch.setattr(pipeline, "orchestrate_query", raise_recursion)

    response = run_query("sum salary", source, config=_static_config(config))

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "query_too_complex"
    assert response.error.details["kind"] == "recursion"
    assert response.data == {}
    assert not (tmp_path / "book_assistant.xlsx").exists()


def test_validation_error_envelope_is_json_serializable(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    try:
        HeaderConfig.model_validate(
            {"start_row": 1, "row_count": 2, "mode": "single"}
        )
    except ValidationError as exc:
        captured = exc
    else:  # pragma: no cover - the fixture above is intentionally invalid
        pytest.fail("expected a Pydantic ValidationError")

    def raise_validation(*args: Any, **kwargs: Any) -> Any:
        raise captured

    monkeypatch.setattr(pipeline, "orchestrate_query", raise_validation)

    response = run_query("sum salary", source, config=_static_config(config))
    payload = response.model_dump(mode="json")

    assert payload["error"]["code"] == "validation_error"
    errors = payload["error"]["details"]["errors"]
    assert errors[0]["ctx"]["error"]["type"] == "ValueError"


def test_source_mutation_after_planning_is_rejected_end_to_end(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    mutated = _mutated_bytes(tmp_path, source)
    real_plan_operation = pipeline.plan_operation

    def mutate_after_schema(*args: Any, **kwargs: Any) -> Any:
        source.write_bytes(mutated)
        return real_plan_operation(*args, **kwargs)

    monkeypatch.setattr(pipeline, "plan_operation", mutate_after_schema)

    response = run_query("sum salary", source, config=_static_config(config))

    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    assert response.data["execution"]["status"] == "failed"
    assert response.data["execution"]["errors"][0].startswith("stale_workbook:")
    assert not (tmp_path / "book_assistant.xlsx").exists()


def test_query_is_interpreted_once_per_call_and_results_are_stable(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    real_orchestrate = pipeline.orchestrate_query
    calls: list[str] = []

    def counting(*args: Any, **kwargs: Any) -> Any:
        calls.append(str(args[0]))
        return real_orchestrate(*args, **kwargs)

    monkeypatch.setattr(pipeline, "orchestrate_query", counting)
    active_config = _static_config(config)

    first = run_query("sum salary where region is West", source, config=active_config)
    second = run_query("sum salary where region is West", source, config=active_config)

    assert calls == [
        "sum salary where region is West",
        "sum salary where region is West",
    ]
    for key in ("plan_id", "plan_hash", "workbook_hash"):
        assert first.data[key] == second.data[key]
    assert (
        first.data["execution"]["formula"]["formula"]
        == second.data["execution"]["formula"]["formula"]
    )
    assert first.data["execution"]["value"] == second.data["execution"]["value"]
