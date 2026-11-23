"""Excel function registry tests."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from excel_assistant.errors import (
    ConfigurationError,
    FormulaArityError,
    UnknownFunctionError,
)
from excel_assistant.formula.functions import (
    FunctionRegistry,
    FunctionSpec,
    get_default_registry,
    load_registry,
)

pytestmark = pytest.mark.unit


def test_registry_is_loaded(registry: FunctionRegistry) -> None:
    assert len(registry) >= 140
    spec = registry.get("sum")
    assert spec is not None
    assert spec.name == "SUM"
    assert spec.min_args == 1
    assert spec.max_args == 255


def test_lookup_is_case_insensitive(registry: FunctionRegistry) -> None:
    assert registry.is_excel_function("Average")
    assert registry.is_excel_function("AVERAGEIFS")
    assert not registry.is_excel_function("NOT_A_FUNCTION")


def test_collision_detection(registry: FunctionRegistry) -> None:
    assert registry.collision_for("Sum") == "SUM"
    assert registry.collision_for("  sum  ") == "SUM"
    assert registry.collision_for("Total Sum") is None
    assert registry.collision_for("Q1 | Sales") is None


def test_arity_validation(registry: FunctionRegistry) -> None:
    registry.validate_call("SUM", 1)
    registry.validate_call("SUM", 255)

    with pytest.raises(FormulaArityError):
        registry.validate_call("SUM", 0)
    with pytest.raises(FormulaArityError):
        registry.validate_call("SUM", 256)
    with pytest.raises(FormulaArityError):
        registry.validate_call("COUNTIF", 1)


def test_unknown_function_raises(registry: FunctionRegistry) -> None:
    with pytest.raises(UnknownFunctionError):
        registry.require("NOTAFUNCTION")


def test_volatile_functions_are_flagged(registry: FunctionRegistry) -> None:
    today = registry.get("TODAY")
    assert today is not None
    assert today.volatile is True


def test_duplicate_definitions_rejected(tmp_path: Path) -> None:
    path = tmp_path / "functions.json"
    path.write_text(
        json.dumps(
            {
                "functions": [
                    {"name": "SUM", "min_args": 1, "max_args": 2},
                    {"name": "sum", "min_args": 1, "max_args": 2},
                ]
            }
        ),
        encoding="utf-8",
    )
    with pytest.raises(ConfigurationError):
        load_registry(path)


def test_missing_file_raises(tmp_path: Path) -> None:
    with pytest.raises(ConfigurationError):
        load_registry(tmp_path / "missing.json")


def test_invalid_json_raises(tmp_path: Path) -> None:
    path = tmp_path / "bad.json"
    path.write_text("{not json", encoding="utf-8")
    with pytest.raises(ConfigurationError):
        load_registry(path)


def test_invalid_spec_rejected() -> None:
    from pydantic import ValidationError

    with pytest.raises(ValidationError):
        FunctionSpec(name="BROKEN", min_args=3, max_args=2)


def test_default_registry_is_cached() -> None:
    assert get_default_registry() is get_default_registry()
