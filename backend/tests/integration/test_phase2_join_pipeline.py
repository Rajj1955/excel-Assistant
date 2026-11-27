"""Checkpoint B: end-to-end exact-join pipeline and workbook regression tests."""

from __future__ import annotations

import hashlib
import json
from datetime import date
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook

import excel_assistant.pipeline as pipeline
from excel_assistant.config import AppConfig, OrchestrationConfig, PhaseConfig
from excel_assistant.schemas.api import ResponseStatus
from excel_assistant.pipeline import run_query

pytestmark = pytest.mark.integration

INNER_QUERY = (
    "inner join Orders with Customers on customer id "
    "select order id as order_id, name as customer_name"
)
LEFT_QUERY = (
    "left outer join Orders with Customers on customer id "
    "select left.order id as order_id, right.name as customer_name"
)


class _ForbiddenPredictor:
    """A resolved rules join must not consult the advisory model, even if enabled."""

    def predict(self, query: str) -> Any:
        raise AssertionError("a resolved rules join must not consult the model")


def _config(
    config: AppConfig, *, phase: int = 2, semantic_enabled: bool = False
) -> AppConfig:
    return config.model_copy(
        update={
            "phase": PhaseConfig(current_phase=phase),
            "orchestration": OrchestrationConfig(
                semantic_enabled=semantic_enabled
            ),
        }
    )


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _workbook(
    tmp_path: Path,
    name: str,
    left_rows: tuple[tuple[object, ...], ...],
    right_rows: tuple[tuple[object, ...], ...],
    *,
    left_headers: tuple[str, ...] = ("customer id", "order id"),
    right_headers: tuple[str, ...] = ("customer id", "name"),
    left_sheet: str = "Orders",
    right_sheet: str = "Customers",
) -> Path:
    path = tmp_path / name
    workbook = Workbook()
    left = workbook.active
    left.title = left_sheet
    left.append(list(left_headers))
    for row in left_rows:
        left.append(list(row))
    right = workbook.create_sheet(right_sheet)
    right.append(list(right_headers))
    for row in right_rows:
        right.append(list(row))
    workbook.save(path)
    workbook.close()
    return path


def _assert_ok(response: Any) -> dict[str, Any]:
    assert response.status is ResponseStatus.OK
    assert response.data["intent"] == "join"
    assert response.data["source"] == "rules"
    validation = response.data["validation"]
    if validation is not None:
        assert validation["passed"] is True
    execution = response.data["execution"]
    assert execution["status"] == "ok"
    assert execution["formula"] is None
    assert execution["formula_written"] is False
    assert response.data["fidelity"]["has_risks"] is False
    return execution


def _assert_typed_execution_error(response: Any, code: str) -> None:
    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "execution_failed"
    execution = response.data["execution"]
    assert execution["status"] == "failed"
    assert any(item.startswith(f"{code}:") for item in execution["errors"])
    assert any(item.startswith(f"{code}:") for item in response.error.details["errors"])


def test_inner_join_emits_ordered_table_writes_it_and_leaves_source_unchanged(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(
        tmp_path,
        "inner.xlsx",
        ((2, 20), (1, 10), (2, 21)),
        ((1, "Alice"), (2, "Bob")),
    )
    source_hash = _sha256(source)

    response = run_query(
        INNER_QUERY,
        source,
        config=_config(config, semantic_enabled=True),
        session_id="join-inner",
        predictor=_ForbiddenPredictor(),
    )

    execution = _assert_ok(response)
    table = execution["table"]
    assert table["columns"] == ["order_id", "customer_name"]
    assert table["rows"] == [[20, "Bob"], [10, "Alice"], [21, "Bob"]]
    assert table["row_count"] == 3
    assert execution["value"]["value"] == 3

    output_path = Path(execution["output_path"])
    assert output_path.exists()
    output = load_workbook(output_path, data_only=True)
    try:
        sheet = output[config.write.table_sheet_name]
        assert [cell.value for cell in sheet[1]] == table["columns"]
        assert [
            list(row) for row in sheet.iter_rows(min_row=2, values_only=True)
        ] == table["rows"]
    finally:
        output.close()

    assert _sha256(source) == source_hash
    json.dumps(response.model_dump(mode="json"), allow_nan=False)


def test_left_join_keeps_unmatched_left_projections_and_nulls_right(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(
        tmp_path,
        "left.xlsx",
        ((2, 20), (3, 30), (1, 10)),
        ((1, "Alice"),),
    )

    response = run_query(
        LEFT_QUERY, source, config=_config(config), session_id="join-left"
    )

    execution = _assert_ok(response)
    assert execution["table"]["rows"] == [
        [20, None],
        [30, None],
        [10, "Alice"],
    ]
    assert execution["table"]["row_count"] == 3


def test_duplicate_right_keys_raise_a_typed_execution_error(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(
        tmp_path,
        "duplicate-right.xlsx",
        ((1, 10),),
        ((1, "Alice"), (1, "Alicia")),
    )
    source_hash = _sha256(source)

    response = run_query(INNER_QUERY, source, config=_config(config))

    _assert_typed_execution_error(response, "join-duplicate-right-key")
    assert _sha256(source) == source_hash


def test_approximate_join_is_rejected_before_workbook_access(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path, "approximate.xlsx", ((1, 10),), ((1, "Alice"),))

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("approximate joins must not reach the workbook")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(
        "inner join Orders with Customers on customer id using approximate "
        "match select order id as order_id",
        source,
        config=_config(config),
    )

    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert any(
        warning.startswith("unsupported-join-evidence:")
        for warning in response.warnings
    )
    assert "execution" not in response.data


def test_exact_keys_ignore_blank_error_and_unknown_values(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(
        tmp_path,
        "special-keys.xlsx",
        ((None, 1), ("#DIV/0!", 2), ("a", 3), ("b", 4)),
        ((None, "blank"), ("#DIV/0!", "error"), ("A", "alpha")),
    )

    response = run_query(LEFT_QUERY, source, config=_config(config))

    execution = _assert_ok(response)
    assert execution["table"]["rows"] == [
        [1, None],
        [2, None],
        [3, "alpha"],
        [4, None],
    ]


def test_exact_text_keys_treat_wildcards_literally_and_ignore_case(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(
        tmp_path,
        "wildcard.xlsx",
        (("abc*", 1), ("abcdef", 2), ("ABC*", 3)),
        (("abc*", "literal"), ("abcdef", "full")),
    )

    response = run_query(
        "inner join Orders with Customers on customer id "
        "select left.order id as order_id, right.name as customer_name",
        source,
        config=_config(config),
    )

    execution = _assert_ok(response)
    assert execution["table"]["rows"] == [
        [1, "literal"],
        [2, "full"],
        [3, "literal"],
    ]


def test_excel_derived_date_keys_match_without_coercion(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(
        tmp_path,
        "dates.xlsx",
        ((date(2024, 1, 2), 10),),
        ((date(2024, 1, 2), "Alice"),),
        left_headers=("event date", "order id"),
        right_headers=("event date", "name"),
        left_sheet="Events",
        right_sheet="Attendance",
    )

    response = run_query(
        "inner join Events with Attendance on event date "
        "select order id as order_id, left.event date as event_date, "
        "right.name as customer_name",
        source,
        config=_config(config),
    )

    execution = _assert_ok(response)
    assert execution["table"]["columns"] == [
        "order_id",
        "event_date",
        "customer_name",
    ]
    assert execution["table"]["rows"] == [
        [10, "2024-01-02T00:00:00", "Alice"]
    ]


def test_mismatched_key_column_types_are_rejected_before_execution(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(
        tmp_path,
        "type-mismatch.xlsx",
        ((1, 10),),
        (("1", "Alice"),),
    )
    source_hash = _sha256(source)

    response = run_query(INNER_QUERY, source, config=_config(config))

    assert response.status is ResponseStatus.ERROR
    assert response.data["plan_rejection"] == "invalid-field-type"
    assert "execution" not in response.data
    assert _sha256(source) == source_hash


def test_ambiguous_unqualified_projection_is_rejected(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path, "ambiguous-projection.xlsx", ((1, 10),), ((1, "Alice"),))

    response = run_query(
        "inner join Orders with Customers on customer id "
        "select customer id as customer_id",
        source,
        config=_config(config),
    )

    assert response.status is ResponseStatus.ERROR
    assert response.data["plan_rejection"] == "ambiguous-field"
    assert any("qualify" in reason for reason in response.data["plan_reasons"])
    assert "execution" not in response.data


def test_duplicate_aliases_are_clarified_before_workbook_access(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path, "alias.xlsx", ((1, 10),), ((1, "Alice"),))

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("ambiguous join evidence must not reach the workbook")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(
        "inner join Orders with Customers on customer id "
        "select order id as amount, name as AMOUNT",
        source,
        config=_config(config),
    )

    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert any(
        warning.startswith("ambiguous-join-evidence:")
        for warning in response.warnings
    )
    assert "execution" not in response.data


def test_unsupported_join_type_is_rejected_before_workbook_access(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path, "unsupported.xlsx", ((1, 10),), ((1, "Alice"),))

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("unsupported join types must not reach the workbook")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(
        "right join Orders with Customers on customer id "
        "select order id as order_id",
        source,
        config=_config(config),
    )

    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert any(
        warning.startswith("unsupported-join-evidence:")
        for warning in response.warnings
    )
    assert "execution" not in response.data


def test_phase_one_rejects_join_before_workbook_access(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path, "phase-one.xlsx", ((1, 10),), ((1, "Alice"),))

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("Phase 1 join must not reach the workbook layer")

    monkeypatch.setattr(pipeline, "load_workbook_schema", forbidden)

    response = run_query(INNER_QUERY, source, config=_config(config, phase=1))

    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.operation == "join"
    assert response.unsupported.required_phase == 2
    assert "execution" not in response.data


def test_repeated_join_runs_are_offline_and_deterministic(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(
        tmp_path,
        "deterministic.xlsx",
        ((1, 10), (2, 20)),
        ((1, "Alice"), (2, "Bob")),
    )
    active = _config(config)

    first = run_query(INNER_QUERY, source, config=active, session_id="first")
    second = run_query(INNER_QUERY, source, config=active, session_id="second")

    first_execution = _assert_ok(first)
    second_execution = _assert_ok(second)
    assert first.data["plan_id"] == second.data["plan_id"]
    assert first.data["plan_hash"] == second.data["plan_hash"]
    assert first_execution["table"] == second_execution["table"]
    assert (
        first_execution["audit"]["ast_hash"]
        == second_execution["audit"]["ast_hash"]
    )
    assert (
        first_execution["audit"]["workbook_hash"]
        == second_execution["audit"]["workbook_hash"]
    )
