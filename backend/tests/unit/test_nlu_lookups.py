"""Structured lookup evidence tests for the Checkpoint 1 NLU contract."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

from excel_assistant.nlu.lookups import parse_lookup_evidence
from excel_assistant.nlu.preprocessing import preprocess_query
from excel_assistant.nlu.rules import interpret_query
from excel_assistant.schemas.nlu import (
    Intent,
    LookupMethod,
    LookupSpec,
    NLUResult,
    NegationScope,
)

pytestmark = pytest.mark.unit

_PACKAGE_ROOT = Path(__file__).resolve().parents[2] / "excel_assistant"


def evidence(query: str) -> LookupSpec:
    return parse_lookup_evidence(preprocess_query(query)).spec


def test_vlookup_evidence_is_complete_and_unresolved() -> None:
    spec = evidence("vlookup salary for employee 101 by employee id in Employees")

    assert spec.mode is LookupMethod.VLOOKUP
    assert spec.lookup_value == 101
    assert spec.lookup_field is not None
    assert spec.lookup_field.value == "employee id"
    assert spec.lookup_field.raw_text == "employee id"
    assert spec.return_field is not None
    assert spec.return_field.value == "salary"
    assert spec.return_field.raw_text == "salary"
    assert spec.sheet is not None
    assert spec.sheet.value == "employees"
    assert spec.sheet.raw_text == "Employees"
    assert spec.approximate is False
    assert spec.warnings == ()


def test_xlookup_evidence_supports_trailing_sheet_reference() -> None:
    spec = evidence("xlookup salary by employee id for 101 in Employees")

    assert spec.mode is LookupMethod.XLOOKUP
    assert spec.lookup_value == 101
    assert spec.lookup_field is not None
    assert spec.lookup_field.value == "employee id"
    assert spec.return_field is not None
    assert spec.return_field.value == "salary"
    assert spec.sheet is not None
    assert spec.sheet.value == "employees"
    assert spec.warnings == ()


@pytest.mark.parametrize(
    "query",
    [
        "index match salary by employee id for E101 in Employees",
        "index-match salary by employee id for E101 in Employees",
    ],
)
def test_index_match_evidence_preserves_text_value(query: str) -> None:
    spec = evidence(query)

    assert spec.mode is LookupMethod.INDEX_MATCH
    assert spec.lookup_value == "E101"
    assert spec.lookup_field is not None
    assert spec.lookup_field.value == "employee id"
    assert spec.return_field is not None
    assert spec.return_field.value == "salary"
    assert spec.sheet is not None
    assert spec.sheet.value == "employees"
    assert spec.warnings == ()


@pytest.mark.parametrize(
    ("query", "method"),
    [
        ("VLOOKUP salary for 101 by id in Employees", LookupMethod.VLOOKUP),
        ("vlookup salary for 101 by id in Employees", LookupMethod.VLOOKUP),
        ("XLOOKUP salary for 101 by id in Employees", LookupMethod.XLOOKUP),
        ("xlookup salary for 101 by id in Employees", LookupMethod.XLOOKUP),
        ("INDEX MATCH salary for 101 by id in Employees", LookupMethod.INDEX_MATCH),
        ("index-match salary for 101 by id in Employees", LookupMethod.INDEX_MATCH),
    ],
)
def test_method_aliases_normalize_deterministically(
    query: str,
    method: LookupMethod,
) -> None:
    assert evidence(query).mode is method


def test_generic_lookup_without_method_is_recognised_but_not_executable() -> None:
    result = interpret_query("look up salary in the Employees sheet").result

    assert result.intent is Intent.LOOKUP
    assert result.lookup is not None
    assert result.lookup.mode is None
    assert result.lookup.lookup_value is None
    assert any(
        warning.startswith("missing-lookup-method:") for warning in result.warnings
    )


def test_operation_negation_is_preserved_with_lookup_evidence() -> None:
    result = interpret_query(
        "do not vlookup salary for employee 101 by employee id in Employees"
    ).result

    assert result.intent is Intent.LOOKUP
    assert result.modifiers.negated is True
    assert result.modifiers.negation_scope is NegationScope.OPERATION
    assert any(warning.startswith("operation-negated:") for warning in result.warnings)
    assert result.lookup is not None
    assert result.lookup.mode is LookupMethod.VLOOKUP
    assert result.lookup.lookup_value == 101
    assert result.lookup.return_field is not None
    assert result.lookup.return_field.value == "salary"


def test_multiple_lookup_methods_are_ambiguous() -> None:
    spec = evidence("vlookup and xlookup salary for 101 by employee id in Employees")

    assert spec.mode is None
    assert any(
        warning.startswith(
            "ambiguous-lookup-evidence: multiple distinct lookup methods"
        )
        for warning in spec.warnings
    )


@pytest.mark.parametrize(
    "query",
    [
        "vlookup salary for *101 by employee id in Employees",
        "vlookup salary for >101 by employee id in Employees",
        "vlookup salary for =1+1 by employee id in Employees",
    ],
)
def test_unsafe_lookup_values_are_withheld(query: str) -> None:
    spec = evidence(query)

    assert spec.lookup_value is None
    assert any(
        warning.startswith("unsupported-lookup-value:") for warning in spec.warnings
    )
    assert spec.return_field is not None
    assert spec.return_field.value == "salary"


def test_explicit_empty_value_is_distinct_from_missing_value() -> None:
    spec = evidence('xlookup salary by employee id for "" in Employees')

    assert spec.lookup_value == ""
    assert not any(
        warning.startswith("missing-lookup-value:") for warning in spec.warnings
    )


def test_quoted_numeric_value_stays_text() -> None:
    spec = evidence('xlookup salary by employee id for "101" in Employees')

    assert spec.lookup_value == "101"
    assert isinstance(spec.lookup_value, str)
    assert spec.warnings == ()


def test_multiple_return_fields_are_ambiguous() -> None:
    spec = evidence("vlookup salary and department for 101 by employee id in Employees")

    assert spec.return_field is None
    assert any(
        warning.startswith("ambiguous-lookup-evidence: multiple return fields")
        for warning in spec.warnings
    )


def test_multiple_key_fields_are_ambiguous() -> None:
    spec = evidence(
        "vlookup salary for 101 by employee id and department in Employees"
    )

    assert spec.lookup_field is None
    assert any(
        warning.startswith("ambiguous-lookup-evidence: multiple key fields")
        for warning in spec.warnings
    )


def test_multiple_lookup_values_are_ambiguous() -> None:
    spec = evidence(
        "vlookup salary for employee 101 for 102 by employee id in Employees"
    )

    assert spec.lookup_value is None
    assert any(
        warning.startswith("ambiguous-lookup-evidence: multiple lookup values")
        for warning in spec.warnings
    )


def test_multiple_sheets_are_ambiguous() -> None:
    spec = evidence(
        "vlookup salary for 101 by employee id in Employees and Departments"
    )

    assert spec.sheet is None
    assert spec.context_sheet is None
    assert any(
        warning.startswith("ambiguous-lookup-evidence: multiple worksheets")
        for warning in spec.warnings
    )


def test_explicit_sheet_roles_are_distinct() -> None:
    spec = evidence(
        "vlookup salary for employee 101 by employee id on lookup source sheet "
        "Payroll in context sheet Employees"
    )

    assert spec.sheet is not None
    assert spec.sheet.value == "payroll"
    assert spec.context_sheet is not None
    assert spec.context_sheet.value == "employees"
    assert spec.warnings == ()
    assert spec.return_field is not None
    assert spec.return_field.value == "salary"
    assert spec.lookup_field is not None
    assert spec.lookup_field.value == "employee id"


def test_one_unlabelled_sheet_completes_an_explicit_source_role() -> None:
    spec = evidence(
        "vlookup salary for employee 101 by employee id in Employees using "
        "lookup source sheet Payroll"
    )

    assert spec.sheet is not None
    assert spec.sheet.value == "payroll"
    assert spec.context_sheet is not None
    assert spec.context_sheet.value == "employees"
    assert spec.warnings == ()


def test_multiple_sheets_for_one_role_are_ambiguous() -> None:
    spec = evidence(
        "vlookup salary for employee 101 by employee id on lookup source sheet "
        "Payroll on lookup source sheet Benefits"
    )

    assert spec.sheet is None
    assert any(
        warning.startswith("ambiguous-lookup-evidence: multiple worksheets")
        for warning in spec.warnings
    )


def test_role_aware_evidence_survives_json_round_trip() -> None:
    result = interpret_query(
        "xlookup salary by employee id for 101 on lookup source sheet Payroll "
        "in context sheet Employees"
    ).result

    restored = NLUResult.model_validate(result.model_dump(mode="json"))

    assert restored.lookup == result.lookup
    assert restored.lookup is not None
    assert restored.lookup.sheet == result.lookup.sheet
    assert restored.lookup.context_sheet == result.lookup.context_sheet
    assert restored.lookup.context_sheet is not None
    assert restored.lookup.context_sheet.value == "employees"


def test_approximate_lookup_is_marked_unsupported() -> None:
    spec = evidence(
        "approximate vlookup salary for employee 101 by employee id in Employees"
    )

    assert spec.mode is LookupMethod.VLOOKUP
    assert spec.approximate is True
    assert any(
        warning.startswith("unsupported-lookup-approximate:")
        for warning in spec.warnings
    )


def test_named_sheet_entity_keeps_original_case() -> None:
    spec = evidence("vlookup salary from the 'Q1 Data' sheet for 101 by id")

    assert spec.sheet is not None
    assert spec.sheet.raw_text == "Q1 Data"
    assert spec.sheet.value == "q1 data"
    assert spec.lookup_value == 101


def test_lookup_evidence_survives_json_round_trip() -> None:
    result = interpret_query(
        "xlookup salary by employee id for 101 in Employees"
    ).result

    restored = NLUResult.model_validate(result.model_dump(mode="json"))

    assert restored.lookup == result.lookup
    assert restored.lookup is not None
    assert restored.lookup.mode is LookupMethod.XLOOKUP
    assert restored.lookup.lookup_value == 101


def test_non_lookup_results_default_to_no_lookup_evidence() -> None:
    result = interpret_query("sum salary by department").result

    assert result.intent is not Intent.LOOKUP
    assert result.lookup is None
    assert "lookup" in NLUResult.model_fields


def test_lookup_spec_defaults_are_backward_compatible() -> None:
    result = NLUResult(raw_query="sum salary", intent=Intent.AGGREGATE)

    assert result.lookup is None
    assert result.model_dump(mode="json")["lookup"] is None


def test_lookup_parser_is_pure_and_has_no_workbook_access() -> None:
    source = (_PACKAGE_ROOT / "nlu" / "lookups.py").read_text(encoding="utf-8")
    tree = ast.parse(source)
    imported: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            imported.extend(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom):
            imported.append(node.module or "")

    forbidden_roots = {"pandas", "numpy", "openpyxl"}
    forbidden_prefixes = (
        "excel_assistant.workbook",
        "excel_assistant.planning",
        "excel_assistant.execution",
        "excel_assistant.pipeline",
    )
    assert all(name.split(".")[0] not in forbidden_roots for name in imported)
    assert all(not name.startswith(forbidden_prefixes) for name in imported)
    assert "load_workbook" not in source
    assert "read_excel" not in source
