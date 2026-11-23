"""Typed exception hierarchy tests."""

from __future__ import annotations

import pytest

from excel_assistant.errors import (
    AmbiguousEntityError,
    ExcelAssistantError,
    FormulaArityError,
    LLMDisabledError,
    ModelUnavailableError,
    UnsupportedOperationError,
)

pytestmark = pytest.mark.unit


def test_payload_shape() -> None:
    error = ExcelAssistantError("boom", details={"k": "v"})
    payload = error.to_dict()
    assert payload == {"code": "excel_assistant_error", "message": "boom", "details": {"k": "v"}}


def test_unsupported_operation_details() -> None:
    error = UnsupportedOperationError("lookup", required_phase=2, current_phase=1)
    assert error.details == {
        "operation": "lookup",
        "required_phase": 2,
        "current_phase": 1,
    }
    assert "phase 2" in error.message


def test_model_unavailable_message_includes_model() -> None:
    error = ModelUnavailableError("sentence-transformers", "all-MiniLM-L6-v2")
    assert "sentence-transformers" in error.message
    assert "all-MiniLM-L6-v2" in error.message


def test_ambiguous_entity_lists_candidates() -> None:
    error = AmbiguousEntityError("sales", ["Q1 | Sales", "Q2 | Sales"])
    assert error.details["candidates"] == ["Q1 | Sales", "Q2 | Sales"]


def test_specific_codes() -> None:
    assert FormulaArityError("x").to_dict()["code"] == "formula_arity_error"
    assert LLMDisabledError("x").to_dict()["code"] == "llm_disabled"
