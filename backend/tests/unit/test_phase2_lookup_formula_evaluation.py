"""Checkpoint 3: lookup formula generation and independent evaluation."""

from __future__ import annotations

import re
from datetime import date
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

from excel_assistant.config import AppConfig
from excel_assistant.enums import FormulaCompatibility
from excel_assistant.errors import (
    ExecutionError,
    FormulaValidationError,
    PlanningError,
)
from excel_assistant.execution.evaluator import evaluate_plan
from excel_assistant.formula.generator import generate_formula
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.execution import IndependentValue
from excel_assistant.schemas.plan import (
    EmitKind,
    EmitNode,
    FieldRef,
    LookupMode,
    LookupNode,
    OperationPlan,
    ScanNode,
    WriteContent,
    WriteNode,
)
from excel_assistant.schemas.planning import ValidatedPlan, _issue_validated_plan
from excel_assistant.schemas.workbook import ColumnType, WorkbookSchema
from excel_assistant.workbook import load_workbook_schema, open_workbook_source
from tests.planning_helpers import make_column, make_schema

pytestmark = pytest.mark.unit

SHEET = "Employees"
SOURCE_SHEET = "Payroll"


@pytest.fixture
def phase2_config(config: AppConfig) -> AppConfig:
    return config.model_copy(
        update={"phase": config.phase.model_copy(update={"current_phase": 2})}
    )


@pytest.fixture
def lookup_schema() -> WorkbookSchema:
    return make_schema(
        columns=(
            make_column("A", "id", ColumnType.TEXT, index=0),
            make_column("B", "name", ColumnType.TEXT, index=1),
            make_column("C", "amount", ColumnType.NUMERIC, index=2),
        )
    )


def _field(letter: str, header: str) -> FieldRef:
    return FieldRef(key=f"{SHEET}!{letter}", sheet=SHEET, header=header)


def _lookup_nodes(
    mode: LookupMode,
    value: object,
    *,
    key: str = "A",
    return_column: str = "C",
    approximate: bool = False,
) -> tuple[object, ...]:
    return (
        ScanNode(id="scan1", sheet=SHEET),
        LookupNode(
            id="lookup1",
            mode=mode,
            lookup_value=value,  # type: ignore[arg-type]
            lookup_field=_field(key, "id"),
            return_field=_field(return_column, "amount"),
            approximate=approximate,
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
    )


def _validate(
    nodes: tuple[object, ...],
    config: AppConfig,
    schema: WorkbookSchema,
) -> ValidatedPlan:
    return validate_plan(
        OperationPlan.from_nodes(list(nodes), query="phase 2 lookup probe"),  # type: ignore[arg-type]
        config,
        schema,
    )


def _generate(
    nodes: tuple[object, ...],
    config: AppConfig,
    schema: WorkbookSchema,
) -> Any:
    return generate_formula(_validate(nodes, config, schema), schema, config)


def _legacy(config: AppConfig) -> AppConfig:
    return config.model_copy(
        update={
            "formula": config.formula.model_copy(
                update={"compatibility": FormulaCompatibility.LEGACY}
            )
        }
    )


def _typed_schema(
    base: WorkbookSchema,
    types: dict[str, ColumnType],
) -> WorkbookSchema:
    sheet = base.sheets[0].model_copy(
        update={
            "columns": tuple(
                column.model_copy(
                    update={
                        "data_type": types.get(
                            column.column_letter.upper(), column.data_type
                        )
                    }
                )
                for column in base.sheets[0].columns
            )
        }
    )
    return base.model_copy(update={"sheets": (sheet,)})


def _typed_schema_by_sheet(
    base: WorkbookSchema,
    types: dict[str, dict[str, ColumnType]],
) -> WorkbookSchema:
    sheets = tuple(
        sheet.model_copy(
            update={
                "columns": tuple(
                    column.model_copy(
                        update={
                            "data_type": types.get(sheet.name, {})
                            .get(column.column_letter.upper(), column.data_type)
                        }
                    )
                    for column in sheet.columns
                )
            }
        )
        for sheet in base.sheets
    )
    return base.model_copy(update={"sheets": sheets})


@pytest.fixture
def lookup_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "lookups.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["id", "name", "amount"])
    sheet.append(["Ann", "A", 100])
    sheet.append(["bob", "B", None])
    sheet.append(["Cid", "C", "#DIV/0!"])
    sheet.append(["#N/A", "D", 50])
    sheet.append(["Dee", "E", 90])
    workbook.save(path)
    schema = _typed_schema(
        load_workbook_schema(str(path)),
        {"A": ColumnType.TEXT, "B": ColumnType.TEXT, "C": ColumnType.NUMERIC},
    )
    return path, schema


@pytest.fixture
def lookup_source(lookup_workbook: tuple[Path, WorkbookSchema]):
    path, _ = lookup_workbook
    with open_workbook_source(path) as source:
        yield source


def _evaluate(
    nodes: tuple[object, ...],
    config: AppConfig,
    schema: WorkbookSchema,
    source: Any,
) -> Any:
    return evaluate_plan(_validate(nodes, config, schema), source, schema, config)


def _cross_sheet_field(letter: str, header: str) -> FieldRef:
    return FieldRef(
        key=f"{SOURCE_SHEET}!{letter}", sheet=SOURCE_SHEET, header=header
    )


def _cross_sheet_nodes(
    mode: LookupMode,
    value: object,
    *,
    key: str = "A",
    return_column: str = "B",
    source_sheet: str = SOURCE_SHEET,
) -> tuple[object, ...]:
    return (
        ScanNode(id="scan1", sheet=SHEET),
        LookupNode(
            id="lookup1",
            mode=mode,
            lookup_value=value,  # type: ignore[arg-type]
            lookup_field=FieldRef(
                key=f"{source_sheet}!{key}", sheet=source_sheet, header="id"
            ),
            return_field=FieldRef(
                key=f"{source_sheet}!{return_column}",
                sheet=source_sheet,
                header="amount",
            ),
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
    )


@pytest.fixture
def cross_sheet_lookup_workbook(
    tmp_path: Path,
) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "cross_sheet_lookups.xlsx"
    workbook = Workbook()
    context = workbook.active
    context.title = SHEET
    context.append(["id", "region"])
    context.append(["Ann", "West"])
    source = workbook.create_sheet(SOURCE_SHEET)
    source.append(["id", "amount"])
    source.append(["Ann", 100])
    source.append(["bob", None])
    source.append(["Cid", "#DIV/0!"])
    source.append(["Dee", 90])
    source.append(["Eve", 70])
    workbook.save(path)
    schema = _typed_schema_by_sheet(
        load_workbook_schema(str(path)),
        {
            SHEET: {"A": ColumnType.TEXT, "B": ColumnType.TEXT},
            SOURCE_SHEET: {"A": ColumnType.TEXT, "B": ColumnType.NUMERIC},
        },
    )
    return path, schema


@pytest.fixture
def cross_sheet_lookup_source(cross_sheet_lookup_workbook: tuple[Path, WorkbookSchema]):
    path, _ = cross_sheet_lookup_workbook
    with open_workbook_source(path) as source:
        yield source


# ---------------------------------------------------------------------------
# Formula generation
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("mode", "expected_call", "expected_function"),
    [
        (LookupMode.VLOOKUP, "VLOOKUP(\"ANN\",'Employees'!A2:C11,3,0)", "VLOOKUP"),
        (
            LookupMode.XLOOKUP,
            "XLOOKUP(\"ANN\",'Employees'!A2:A11,'Employees'!C2:C11,,0)",
            "XLOOKUP",
        ),
        (
            LookupMode.INDEX_MATCH,
            "MATCH(\"ANN\",'Employees'!A2:A11,0)",
            "INDEX",
        ),
    ],
)
def test_all_modes_generate_exact_linted_formulas(
    mode: LookupMode,
    expected_call: str,
    expected_function: str,
    phase2_config: AppConfig,
    lookup_schema: WorkbookSchema,
) -> None:
    spec = _generate(_lookup_nodes(mode, "Ann"), phase2_config, lookup_schema)

    assert spec is not None
    assert spec.formula.startswith("=IF(")
    assert expected_call in spec.formula
    assert expected_function in spec.functions_used
    assert spec.formula.count("SUMPRODUCT(") == 2
    assert "IFERROR(" not in spec.formula
    assert (
        "SUMPRODUCT(--ISTEXT('Employees'!A2:A11),"
        "--ISNUMBER(MATCH(UPPER('Employees'!A2:A11),{\"ANN\"},0)))"
        in spec.formula
    )
    assert "#VALUE!" in spec.formula
    assert "NA()" in spec.formula
    assert '=""' in spec.formula
    assert spec.compatibility is FormulaCompatibility.MODERN
    assert spec.requires_legacy_array_entry is False
    assert spec.target_cell is None


@pytest.mark.parametrize(
    ("mode", "expected_call"),
    [
        (
            LookupMode.VLOOKUP,
            "VLOOKUP(\"ANN\",'Payroll'!A2:B6,2,0)",
        ),
        (
            LookupMode.XLOOKUP,
            "XLOOKUP(\"ANN\",'Payroll'!A2:A6,'Payroll'!B2:B6,,0)",
        ),
        (
            LookupMode.INDEX_MATCH,
            "MATCH(\"ANN\",'Payroll'!A2:A6,0)",
        ),
    ],
)
def test_cross_sheet_formulas_are_sheet_qualified(
    mode: LookupMode,
    expected_call: str,
    phase2_config: AppConfig,
    cross_sheet_lookup_workbook: tuple[Path, WorkbookSchema],
) -> None:
    _, schema = cross_sheet_lookup_workbook
    spec = _generate(
        _cross_sheet_nodes(mode, "Ann"), phase2_config, schema
    )

    assert spec is not None
    assert expected_call in spec.formula
    assert "'Payroll'!A2:A6" in spec.formula
    assert "IFERROR(" not in spec.formula
    assert spec.formula.count("SUMPRODUCT(") == 2


def test_cross_sheet_formula_quotes_sheet_names_with_spaces(
    phase2_config: AppConfig,
    tmp_path: Path,
) -> None:
    path = tmp_path / "quoted_sheet.xlsx"
    workbook = Workbook()
    context = workbook.active
    context.title = SHEET
    context.append(["id"])
    context.append(["Ann"])
    source = workbook.create_sheet("Payroll Data")
    source.append(["id", "amount"])
    source.append(["Ann", 100])
    workbook.save(path)
    schema = _typed_schema_by_sheet(
        load_workbook_schema(str(path)),
        {"Payroll Data": {"A": ColumnType.TEXT, "B": ColumnType.NUMERIC}},
    )

    spec = _generate(
        _cross_sheet_nodes(
            LookupMode.XLOOKUP, "Ann", source_sheet="Payroll Data"
        ),
        phase2_config,
        schema,
    )

    assert spec is not None
    assert "'Payroll Data'!A2:A2" in spec.formula
    assert "'Payroll Data'!B2:B2" in spec.formula


def test_xlookup_is_gated_for_legacy_profile(
    phase2_config: AppConfig,
    lookup_schema: WorkbookSchema,
) -> None:
    legacy = _legacy(phase2_config)
    with pytest.raises(FormulaValidationError) as info:
        _generate(_lookup_nodes(LookupMode.XLOOKUP, "Ann"), legacy, lookup_schema)
    assert info.value.details["function"] == "XLOOKUP"
    assert info.value.details["compatibility"] == "legacy"
    assert info.value.details["reason"] == "formula-compatibility"
    assert info.value.code == "formula-compatibility"

    for mode in (LookupMode.VLOOKUP, LookupMode.INDEX_MATCH):
        spec = _generate(_lookup_nodes(mode, "Ann"), legacy, lookup_schema)
        assert spec is not None
        assert "XLOOKUP" not in spec.formula
        assert "IFERROR(" not in spec.formula
        assert spec.compatibility is FormulaCompatibility.LEGACY
        assert spec.requires_legacy_array_entry is False


def test_formula_rejects_approximate_lookup_directly(
    phase2_config: AppConfig,
    lookup_schema: WorkbookSchema,
) -> None:
    raw = OperationPlan.from_nodes(
        list(_lookup_nodes(LookupMode.VLOOKUP, "Ann", approximate=True)),
        query="direct issue bypasses planner",
    )
    token = _issue_validated_plan(raw, config=phase2_config, schema=lookup_schema)
    with pytest.raises(FormulaValidationError) as info:
        generate_formula(token, lookup_schema, phase2_config)
    assert info.value.details["reason"] == "lookup-approximate"


def test_formula_rejects_wildcard_lookup_text(
    phase2_config: AppConfig,
    lookup_schema: WorkbookSchema,
) -> None:
    with pytest.raises(FormulaValidationError) as info:
        _generate(_lookup_nodes(LookupMode.VLOOKUP, "Ann*"), phase2_config, lookup_schema)
    assert info.value.details["reason"] == "unsupported-lookup-text"


def test_numeric_guard_uses_array_safe_number_match(
    phase2_config: AppConfig,
    lookup_schema: WorkbookSchema,
) -> None:
    schema = _typed_schema(lookup_schema, {"A": ColumnType.NUMERIC})
    spec = _generate(_lookup_nodes(LookupMode.VLOOKUP, 101), phase2_config, schema)

    assert spec is not None
    assert "IFERROR(" not in spec.formula
    assert (
        "SUMPRODUCT(--ISNUMBER('Employees'!A2:A11),"
        "--ISNUMBER(MATCH('Employees'!A2:A11,{101},0)))"
    ) in spec.formula
    assert "ISTEXT(" not in spec.formula


def test_formula_rejects_left_return_column_for_vlookup(
    phase2_config: AppConfig,
    lookup_schema: WorkbookSchema,
) -> None:
    nodes = _lookup_nodes(LookupMode.VLOOKUP, 5, key="C", return_column="A")
    raw = OperationPlan.from_nodes(list(nodes), query="direct issue")
    token = _issue_validated_plan(raw, config=phase2_config, schema=lookup_schema)
    with pytest.raises(FormulaValidationError) as info:
        generate_formula(token, lookup_schema, phase2_config)
    assert info.value.details["reason"] == "invalid-lookup-layout"


def test_formula_does_not_enable_write_nodes(
    phase2_config: AppConfig,
    lookup_schema: WorkbookSchema,
) -> None:
    nodes = _lookup_nodes(LookupMode.VLOOKUP, "Ann") + (
        WriteNode(
            id="write1",
            target_sheet=SHEET,
            target_cell="F1",
            content=WriteContent.FORMULA,
            source_node="emit1",
        ),
    )
    raw = OperationPlan.from_nodes(list(nodes), query="direct issue")
    token = _issue_validated_plan(raw, config=phase2_config, schema=lookup_schema)
    with pytest.raises(ExecutionError) as info:
        generate_formula(token, lookup_schema, phase2_config)
    assert info.value.details["reason"] == "unsupported-node-sequence"


def test_lookup_is_phase_gated_by_default(
    config: AppConfig,
    lookup_schema: WorkbookSchema,
) -> None:
    with pytest.raises(PlanningError) as info:
        _validate(_lookup_nodes(LookupMode.VLOOKUP, "Ann"), config, lookup_schema)
    assert info.value.details["reason"] == "phase-gated"
    assert info.value.details["required_phase"] == 2
    assert info.value.details["current_phase"] == 1


# ---------------------------------------------------------------------------
# Independent evaluation
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("mode", "value", "expected"),
    [
        (LookupMode.VLOOKUP, "ann", 100),
        (LookupMode.XLOOKUP, "BOB", None),
        (LookupMode.INDEX_MATCH, "dee", 90),
    ],
)
def test_all_modes_evaluate_independently(
    mode: LookupMode,
    value: str,
    expected: int | None,
    phase2_config: AppConfig,
    lookup_workbook: tuple[Path, WorkbookSchema],
    lookup_source: Any,
) -> None:
    _, schema = lookup_workbook
    outcome = _evaluate(
        _lookup_nodes(mode, value), phase2_config, schema, lookup_source
    )

    assert outcome.frame is None
    assert outcome.node_values["lookup1"] == outcome.value
    if expected is None:
        assert outcome.value == IndependentValue(is_nan=True)
    else:
        assert outcome.value.value == expected


def test_error_key_cell_is_ignored(
    phase2_config: AppConfig,
    lookup_workbook: tuple[Path, WorkbookSchema],
    lookup_source: Any,
) -> None:
    _, schema = lookup_workbook
    with pytest.raises(ExecutionError) as info:
        _evaluate(
            _lookup_nodes(LookupMode.VLOOKUP, "#N/A"),
            phase2_config,
            schema,
            lookup_source,
        )
    assert info.value.code == "lookup-no-match"


def test_blank_and_error_returns_are_preserved(
    phase2_config: AppConfig,
    lookup_workbook: tuple[Path, WorkbookSchema],
    lookup_source: Any,
) -> None:
    _, schema = lookup_workbook
    blank = _evaluate(
        _lookup_nodes(LookupMode.VLOOKUP, "bob"),
        phase2_config,
        schema,
        lookup_source,
    )
    errored = _evaluate(
        _lookup_nodes(LookupMode.XLOOKUP, "Cid"),
        phase2_config,
        schema,
        lookup_source,
    )
    assert blank.value == IndependentValue(is_nan=True)
    assert errored.value == IndependentValue(error="#DIV/0!")


def test_duplicate_exact_matches_are_rejected(
    phase2_config: AppConfig,
    tmp_path: Path,
) -> None:
    path = tmp_path / "duplicate.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["id", "amount"])
    sheet.append(["Ann", 100])
    sheet.append(["ann", 200])
    workbook.save(path)
    schema = _typed_schema(
        load_workbook_schema(str(path)),
        {"A": ColumnType.TEXT, "B": ColumnType.NUMERIC},
    )
    nodes = _lookup_nodes(LookupMode.VLOOKUP, "Ann", return_column="B")
    with open_workbook_source(path) as source:
        with pytest.raises(ExecutionError) as info:
            _evaluate(nodes, phase2_config, schema, source)
    assert info.value.code == "lookup-ambiguous"
    assert info.value.details["reason"] == "lookup-ambiguous"
    assert info.value.details["match_count"] == 2


def test_missing_match_is_rejected(
    phase2_config: AppConfig,
    lookup_workbook: tuple[Path, WorkbookSchema],
    lookup_source: Any,
) -> None:
    _, schema = lookup_workbook
    with pytest.raises(ExecutionError) as info:
        _evaluate(
            _lookup_nodes(LookupMode.INDEX_MATCH, "nobody"),
            phase2_config,
            schema,
            lookup_source,
        )
    assert info.value.code == "lookup-no-match"
    assert info.value.details["reason"] == "lookup-no-match"


def test_strict_number_text_matching(
    phase2_config: AppConfig,
    tmp_path: Path,
) -> None:
    path = tmp_path / "strict-types.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["id", "amount"])
    sheet.append(["1", 10])
    sheet.append(["2", 20])
    workbook.save(path)
    base = load_workbook_schema(str(path))
    text_schema = _typed_schema(
        base, {"A": ColumnType.TEXT, "B": ColumnType.NUMERIC}
    )
    numeric_schema = _typed_schema(
        base, {"A": ColumnType.NUMERIC, "B": ColumnType.NUMERIC}
    )

    with open_workbook_source(path) as source:
        text_outcome = _evaluate(
            _lookup_nodes(LookupMode.VLOOKUP, "1", return_column="B"),
            phase2_config,
            text_schema,
            source,
        )
        with pytest.raises(ExecutionError) as info:
            _evaluate(
                _lookup_nodes(LookupMode.VLOOKUP, 1, return_column="B"),
                phase2_config,
                numeric_schema,
                source,
            )

    assert text_outcome.value.value == 10
    assert info.value.code == "lookup-no-match"


def test_evaluator_rejects_wildcard_lookup_text(
    phase2_config: AppConfig,
    lookup_workbook: tuple[Path, WorkbookSchema],
    lookup_source: Any,
) -> None:
    _, schema = lookup_workbook
    with pytest.raises(ExecutionError) as info:
        _evaluate(
            _lookup_nodes(LookupMode.XLOOKUP, "Ann*"),
            phase2_config,
            schema,
            lookup_source,
        )
    assert info.value.code == "lookup-unsupported-text"


def test_validated_plan_admission_is_preserved(
    phase2_config: AppConfig,
    lookup_schema: WorkbookSchema,
    lookup_source: Any,
) -> None:
    raw = OperationPlan.from_nodes(
        list(_lookup_nodes(LookupMode.VLOOKUP, "Ann")), query="unvalidated"
    )
    with pytest.raises(PlanningError) as generation:
        generate_formula(raw, lookup_schema, phase2_config)  # type: ignore[arg-type]
    assert generation.value.details["reason"] == "invalid-plan"

    with pytest.raises(PlanningError) as evaluation:
        evaluate_plan(raw, lookup_source, lookup_schema, phase2_config)  # type: ignore[arg-type]
    assert evaluation.value.details["reason"] == "invalid-plan"


# ---------------------------------------------------------------------------
# Formula/evaluator parity
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("mode", tuple(LookupMode))
def test_formula_ranges_and_value_match_independent_lookup(
    mode: LookupMode,
    phase2_config: AppConfig,
    lookup_workbook: tuple[Path, WorkbookSchema],
    lookup_source: Any,
) -> None:
    _, schema = lookup_workbook
    nodes = _lookup_nodes(mode, "ann")
    plan = _validate(nodes, phase2_config, schema)
    spec = generate_formula(plan, schema, phase2_config)
    outcome = evaluate_plan(plan, lookup_source, schema, phase2_config)

    assert spec is not None
    assert spec.formula == spec.formula.strip()
    assert "'Employees'!A2:A6" in spec.formula
    if mode is LookupMode.VLOOKUP:
        assert "'Employees'!A2:C6" in spec.formula
    else:
        assert "'Employees'!C2:C6" in spec.formula
    assert spec.formula.count("SUMPRODUCT(") == 2
    assert outcome.value.value == 100
    worksheet = lookup_source.workbook_values[SHEET]
    assert worksheet["C2"].value == 100


@pytest.mark.parametrize("mode", tuple(LookupMode))
def test_cross_sheet_formula_ranges_match_independent_lookup(
    mode: LookupMode,
    phase2_config: AppConfig,
    cross_sheet_lookup_workbook: tuple[Path, WorkbookSchema],
    cross_sheet_lookup_source: Any,
) -> None:
    _, schema = cross_sheet_lookup_workbook
    nodes = _cross_sheet_nodes(mode, "ann")
    plan = _validate(nodes, phase2_config, schema)
    spec = generate_formula(plan, schema, phase2_config)
    outcome = evaluate_plan(plan, cross_sheet_lookup_source, schema, phase2_config)

    assert spec is not None
    assert "'Payroll'!A2:A6" in spec.formula
    assert outcome.value.value == 100
    worksheet = cross_sheet_lookup_source.workbook_values[SOURCE_SHEET]
    assert worksheet["B2"].value == 100


@pytest.mark.parametrize(
    ("value", "expectation", "formula_marker"),
    [
        ("ann", "value", '"ANN"'),
        ("bob", "blank", '=""'),
        ("Cid", "error", '"CID"'),
        ("nobody", "no-match", "NA()"),
    ],
)
def test_cross_sheet_formula_guard_and_evaluator_agree(
    value: str,
    expectation: str,
    formula_marker: str,
    phase2_config: AppConfig,
    cross_sheet_lookup_workbook: tuple[Path, WorkbookSchema],
    cross_sheet_lookup_source: Any,
) -> None:
    _, schema = cross_sheet_lookup_workbook
    nodes = _cross_sheet_nodes(LookupMode.XLOOKUP, value)
    spec = _generate(nodes, phase2_config, schema)
    assert spec is not None
    assert formula_marker in spec.formula

    if expectation == "no-match":
        with pytest.raises(ExecutionError) as info:
            _evaluate(
                nodes, phase2_config, schema, cross_sheet_lookup_source
            )
        assert info.value.code == "lookup-no-match"
        return

    outcome = _evaluate(nodes, phase2_config, schema, cross_sheet_lookup_source)
    if expectation == "value":
        assert outcome.value.value == 100
    elif expectation == "blank":
        assert outcome.value == IndependentValue(is_nan=True)
    else:
        assert outcome.value == IndependentValue(error="#DIV/0!")


def test_cross_sheet_duplicate_exact_match_is_rejected(
    phase2_config: AppConfig,
    tmp_path: Path,
) -> None:
    path = tmp_path / "cross_sheet_duplicate.xlsx"
    workbook = Workbook()
    context = workbook.active
    context.title = SHEET
    context.append(["id"])
    context.append(["Ann"])
    source = workbook.create_sheet(SOURCE_SHEET)
    source.append(["id", "amount"])
    source.append(["Ann", 100])
    source.append(["ann", 200])
    workbook.save(path)
    schema = _typed_schema_by_sheet(
        load_workbook_schema(str(path)),
        {SOURCE_SHEET: {"A": ColumnType.TEXT, "B": ColumnType.NUMERIC}},
    )

    with open_workbook_source(path) as source_view:
        with pytest.raises(ExecutionError) as info:
            _evaluate(
                _cross_sheet_nodes(LookupMode.VLOOKUP, "Ann"),
                phase2_config,
                schema,
                source_view,
            )

    assert info.value.code == "lookup-ambiguous"
    assert info.value.details["match_count"] == 2


@pytest.mark.parametrize(
    ("value", "expectation", "formula_marker"),
    [
        ("ann", "value", '"ANN"'),
        ("bob", "blank", '=""'),
        ("Cid", "error", '"CID"'),
        ("nobody", "no-match", "NA()"),
    ],
)
def test_formula_guard_and_evaluator_agree_on_special_outcomes(
    value: str,
    expectation: str,
    formula_marker: str,
    phase2_config: AppConfig,
    lookup_workbook: tuple[Path, WorkbookSchema],
    lookup_source: Any,
) -> None:
    _, schema = lookup_workbook
    nodes = _lookup_nodes(LookupMode.XLOOKUP, value)
    spec = _generate(nodes, phase2_config, schema)
    assert spec is not None
    assert formula_marker in spec.formula

    if expectation == "no-match":
        with pytest.raises(ExecutionError) as info:
            _evaluate(nodes, phase2_config, schema, lookup_source)
        assert info.value.code == "lookup-no-match"
        return

    outcome = _evaluate(nodes, phase2_config, schema, lookup_source)
    if expectation == "value":
        assert outcome.value.value == 100
    elif expectation == "blank":
        assert outcome.value == IndependentValue(is_nan=True)
    else:
        assert outcome.value == IndependentValue(error="#DIV/0!")


def test_duplicate_guard_is_encoded_in_the_formula(
    phase2_config: AppConfig,
    lookup_workbook: tuple[Path, WorkbookSchema],
) -> None:
    _, schema = lookup_workbook
    spec = _generate(
        _lookup_nodes(LookupMode.VLOOKUP, "Ann"), phase2_config, schema
    )
    assert spec is not None
    assert "#VALUE!" in spec.formula
    assert re.search(r"SUMPRODUCT\(.*\)>1", spec.formula) is not None


def test_date_and_boolean_literals_are_linted(
    phase2_config: AppConfig,
    tmp_path: Path,
) -> None:
    path = tmp_path / "typed.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["when", "active", "amount"])
    sheet.append([date(2024, 1, 5), True, 100])
    workbook.save(path)
    schema = _typed_schema(
        load_workbook_schema(str(path)),
        {
            "A": ColumnType.DATE,
            "B": ColumnType.BOOLEAN,
            "C": ColumnType.NUMERIC,
        },
    )

    date_nodes = (
        ScanNode(id="scan1", sheet=SHEET),
        LookupNode(
            id="lookup1",
            mode=LookupMode.VLOOKUP,
            lookup_value="2024-01-05",
            lookup_field=_field("A", "when"),
            return_field=_field("C", "amount"),
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
    )
    boolean_nodes = (
        ScanNode(id="scan1", sheet=SHEET),
        LookupNode(
            id="lookup1",
            mode=LookupMode.XLOOKUP,
            lookup_value=True,
            lookup_field=_field("B", "active"),
            return_field=_field("C", "amount"),
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
    )
    fractional_date_nodes = (
        ScanNode(id="scan1", sheet=SHEET),
        LookupNode(
            id="lookup1",
            mode=LookupMode.VLOOKUP,
            lookup_value="2024-01-05T06:07:08.5",
            lookup_field=_field("A", "when"),
            return_field=_field("C", "amount"),
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
    )

    date_spec = _generate(date_nodes, phase2_config, schema)
    boolean_spec = _generate(boolean_nodes, phase2_config, schema)
    fractional_spec = _generate(fractional_date_nodes, phase2_config, schema)
    assert date_spec is not None and boolean_spec is not None
    assert fractional_spec is not None
    assert "DATE(2024,1,5)" in date_spec.formula
    assert "TIME(6,7,8.5)" in fractional_spec.formula
    assert "TRUE()" in boolean_spec.formula
    assert "CHOOSE({1},DATE(2024,1,5))" in date_spec.formula
    assert "MATCH('Employees'!B2:B2,{TRUE},0)" in boolean_spec.formula
    for spec in (date_spec, boolean_spec, fractional_spec):
        assert "IFERROR(" not in spec.formula

    with open_workbook_source(path) as source:
        date_outcome = _evaluate(date_nodes, phase2_config, schema, source)
        boolean_outcome = _evaluate(boolean_nodes, phase2_config, schema, source)
    assert date_outcome.value.value == 100
    assert boolean_outcome.value.value == 100
